"""Probe whether this PC can host xlvbesync.

Starts one hidden Excel that this script owns. It exercises the VBA project
on a new unsaved workbook, then on a throwaway .xlsm it saves and reopens,
then on a throwaway .xlam it installs, swaps, and uninstalls. Those files
live under TEMP and are deleted. An Excel you already have open is left
alone, and none of your workbooks or add-ins are opened or uninstalled.

Excel COM goes through ``xlvbesync.core``. Registry, files, zip, and hashing
stay in this script.

If the script hangs, Excel has a modal dialog open. Press Esc in that
window, or press Ctrl+C here.

From the repository root::

    python scripts/test_xlvbesync_capability.py

Exit codes:
    0  VBProject write, open-workbook inject, xlam swap, WebView2 round trip,
       local SQLite concurrency, pywin32, and watchdog work
    1  VBProject write works, but a secondary capability does not
    3  only the cscript fallback can drive VBProject
    2  VBProject automation is blocked
"""

from __future__ import annotations

import contextlib
import ctypes
import gc
import hashlib
import io
import os
import platform
import shutil
import statistics
import struct
import subprocess
import sys
import tempfile
import time
import winreg
import zipfile
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from xlvbesync.core.console import info

REPORT_NAME = "xlvbesync-capability-report-py.txt"
PROBE_MARK = "xlvbesync-probe-"
OFFICE_VERSIONS = ("14.0", "15.0", "16.0")
# xlOpenXMLWorkbookMacroEnabled, xlOpenXMLAddIn.
XL_XLSM = 52
XL_XLAM = 55
# msoAutomationSecurityLow. Applied only to the probe's own Excel instance so
# Application.Run can execute the procedure this script just wrote. It does
# not change Trust Center.
MSO_AUTOMATION_SECURITY_LOW = 1
VBA_WARNING_LABELS = {
    1: "enable all",
    2: "disable with notification",
    3: "disable except signed",
    4: "disable all",
}
CI_LABELS = {0: "Off", 1: "Audit", 2: "Enforced"}

CSCRIPT_VBS = r"""On Error Resume Next
Dim xl, wb, proj, comp, got, ver
Set xl = CreateObject("Excel.Application")
If Err.Number <> 0 Then
    WScript.Echo "COM_FAIL " & Err.Number & " " & Err.Description
    WScript.Quit 2
End If
xl.Visible = False
xl.DisplayAlerts = False
Err.Clear
Set wb = xl.Workbooks.Add()
If Err.Number <> 0 Then
    WScript.Echo "COM_FAIL Workbooks.Add " & Err.Number & " " & Err.Description
    xl.Quit
    WScript.Quit 2
End If
Err.Clear
Set proj = wb.VBProject
If Err.Number <> 0 Then
    WScript.Echo "VBOM_FAIL " & Err.Number & " " & Err.Description
    wb.Close False
    xl.Quit
    WScript.Quit 3
End If
Err.Clear
Set comp = proj.VBComponents.Add(1)
If Err.Number <> 0 Then
    WScript.Echo "WRITE_FAIL Add " & Err.Number & " " & Err.Description
    wb.Close False
    xl.Quit
    WScript.Quit 3
End If
comp.Name = "XlvbesyncProbeMod"
comp.CodeModule.AddFromString "Public Function XlvbesyncProbe() As Long" & vbCrLf & "    XlvbesyncProbe = 1" & vbCrLf & "End Function" & vbCrLf
If Err.Number <> 0 Then
    WScript.Echo "WRITE_FAIL AddFromString " & Err.Number & " " & Err.Description
    wb.Close False
    xl.Quit
    WScript.Quit 3
End If
got = comp.CodeModule.Lines(1, comp.CodeModule.CountOfLines)
ver = xl.Version
proj.VBComponents.Remove comp
wb.Close False
xl.Quit
If InStr(1, got, "XlvbesyncProbe", 1) = 0 Then
    WScript.Echo "WRITE_FAIL readback"
    WScript.Quit 3
End If
WScript.Echo "VBOM_OK Excel " & ver
WScript.Quit 0
"""


class Probe:
    """Collected report lines and the flags that decide the exit code."""

    def __init__(self) -> None:
        self.lines: list[str] = []
        self.excel = False
        self.vbom_read = False
        self.vbom_write = False
        self.import_ok = False
        self.document = False
        self.open_inject = False
        self.addin_swap = False
        self.pywin32 = False
        self.watchdog = False
        self.cscript_write = False
        self.webview = False
        self.webview_checked = False
        self.sqlite_local = False
        self.sqlite_share_failed = False
        self.sqlite_share_ok = False
        self.timing_median: float | None = None
        self.excel_version: str | None = None
        self.temp_dir: Path | None = None

    def line(self, text: str = "") -> None:
        self.lines.append(text)
        info(text)

    def section(self, title: str) -> None:
        self.line("")
        self.line(f"== {title} ==")

    def result(
        self,
        name: str,
        status: str,
        detail: str = "",
        remedy: str = "",
    ) -> None:
        tags = {"ok": "[ ok ]", "warn": "[warn]", "fail": "[fail]"}
        text = f"{tags[status]} {name}"
        if detail:
            text = f"{text} - {detail}"
        self.line(text)
        if remedy:
            self.line(f"       {remedy}")

    def exit_code(self) -> int:
        core = (
            self.excel
            and self.vbom_read
            and self.vbom_write
            and self.import_ok
            and self.document
        )
        if (
            core
            and self.pywin32
            and self.watchdog
            and self.open_inject
            and self.addin_swap
            and self.webview
            and self.sqlite_local
            and not self.sqlite_share_failed
        ):
            return 0
        if core:
            return 1
        if self.excel and self.vbom_read and self.vbom_write:
            return 1
        if self.cscript_write:
            return 3
        return 2


def describe_exc(exc: BaseException) -> str:
    """Plain-language COM or probe failure, with the HRESULT when there is one."""
    from xlvbesync.core.errors import XlvbesyncError, com_description, hresult_of

    if isinstance(exc, XlvbesyncError):
        return exc.message
    text = com_description(exc)
    hr = hresult_of(exc)
    if hr is None:
        return text or str(exc)
    return f"{text} (0x{hr & 0xFFFFFFFF:08X})"


def function_body(name: str, value: int) -> str:
    return (
        f"Public Function {name}() As Long\r\n"
        f"    {name} = {value}\r\n"
        f"End Function\r\n"
    )


def excel_pids() -> set[int]:
    """Process ids of EXCEL.EXE, used only to avoid quitting a session we did not start."""
    try:
        out = subprocess.check_output(
            ["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH"],
            text=True,
            errors="replace",
            timeout=15,
        )
    except (OSError, subprocess.SubprocessError):
        return set()
    pids: set[int] = set()
    for raw in out.splitlines():
        line = raw.strip()
        if not line or line.upper().startswith("INFO:"):
            continue
        parts = [part.strip('"') for part in line.split(",")]
        if len(parts) >= 2 and parts[1].isdigit():
            pids.add(int(parts[1]))
    return pids


def pid_from_hwnd(app: Any) -> int | None:
    """PID of this Application. A hidden Excel still has a window handle."""
    try:
        hwnd = int(app.Hwnd)
    except Exception:  # noqa: BLE001 - late-bound COM
        return None
    if hwnd == 0:
        return None
    pid = ctypes.c_ulong()
    ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    value = int(pid.value)
    return value or None


def owned_pids(app: Any, before: set[int]) -> set[int]:
    """PIDs that appeared for the Excel this probe launched."""
    owned: set[int] = set()
    pid = pid_from_hwnd(app)
    if pid is not None and pid not in before:
        owned.add(pid)
    deadline = time.monotonic() + 2
    while time.monotonic() < deadline:
        owned |= excel_pids() - before
        if owned:
            break
        time.sleep(0.2)
    return owned


def stop_owned(probe: Probe, pids: set[int]) -> None:
    """Quit leftovers from the probe's own Excel. Never touches any other PID."""
    if not pids:
        return
    deadline = time.monotonic() + 3
    while time.monotonic() < deadline and (pids & excel_pids()):
        time.sleep(0.3)
    live = pids & excel_pids()
    if not live:
        return
    for pid in sorted(live):
        with contextlib.suppress(OSError, subprocess.SubprocessError):
            subprocess.run(
                ["taskkill", "/PID", str(pid), "/F"],
                capture_output=True,
                timeout=15,
                check=False,
            )
    probe.result(
        "Excel cleanup",
        "warn",
        f"Stopped Excel PID {', '.join(str(pid) for pid in sorted(live))}, "
        "started by this probe. Quit did not exit in time.",
    )


def enum_subkeys(root: int, path: str) -> list[str] | None:
    """Child key names, or None when the key does not exist."""
    try:
        key = winreg.OpenKey(root, path)
    except FileNotFoundError:
        return None
    try:
        names: list[str] = []
        index = 0
        while True:
            try:
                names.append(winreg.EnumKey(key, index))
            except OSError:
                break
            index += 1
        return names
    finally:
        winreg.CloseKey(key)


def query_value(root: int, path: str, name: str) -> Any | None:
    try:
        with winreg.OpenKey(root, path) as key:
            value, _typ = winreg.QueryValueEx(key, name)
            return value
    except OSError:
        return None


def office_versions() -> list[str]:
    versions = list(OFFICE_VERSIONS)
    roots = (
        (winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office"),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Office"),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Office"),
    )
    for root, path in roots:
        children = enum_subkeys(root, path)
        if not children:
            continue
        for name in children:
            if name not in versions and name.replace(".", "", 1).isdigit() and "." in name:
                versions.append(name)
    return versions


def open_writable(subkey: str) -> Any | None:
    """HKCU key opened for delete. ``OpenKey`` without KEY_SET_VALUE cannot delete values."""
    try:
        return winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            subkey,
            0,
            winreg.KEY_READ | winreg.KEY_SET_VALUE,
        )
    except OSError:
        return None


def scrub_probe_registrations(extra_versions: tuple[str, ...] = ()) -> int:
    """Delete OPEN and Add-in Manager values whose path is one of this probe's files.

    Excel rewrites the add-in list from memory on quit, so this has to run
    again after the probe's Excel has exited. Only values containing
    ``xlvbesync-probe-`` are removed.
    """
    versions = office_versions()
    for version in extra_versions:
        if version and version not in versions:
            versions.append(version)
    removed = 0
    for version in versions:
        for subkey in (
            rf"Software\Microsoft\Office\{version}\Excel\Options",
            rf"Software\Microsoft\Office\{version}\Excel\Add-in Manager",
        ):
            key = open_writable(subkey)
            if key is None:
                continue
            try:
                doomed: list[str] = []
                index = 0
                while True:
                    try:
                        name, data, _typ = winreg.EnumValue(key, index)
                    except OSError:
                        break
                    index += 1
                    blob = f"{name}\n{data}"
                    if PROBE_MARK.casefold() in blob.casefold():
                        doomed.append(name)
                for name in doomed:
                    try:
                        winreg.DeleteValue(key, name)
                        removed += 1
                    except OSError:
                        pass
            finally:
                winreg.CloseKey(key)
    return removed


def delete_key_tree(root: int, subkey: str) -> None:
    children = enum_subkeys(root, subkey)
    if children is None:
        return
    for child in children:
        delete_key_tree(root, f"{subkey}\\{child}")
    with contextlib.suppress(OSError):
        winreg.DeleteKey(root, subkey)


def exe_machine(path: Path) -> str:
    """PE machine of excel.exe: x86 or x64."""
    with path.open("rb") as handle:
        handle.seek(0x3C)
        pe = int.from_bytes(handle.read(4), "little")
        handle.seek(pe + 4)
        machine = int.from_bytes(handle.read(2), "little")
    return {0x14C: "x86", 0x8664: "x64"}.get(machine, hex(machine))


def find_excel_exe() -> Path | None:
    for path in (
        r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe",
        r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\excel.exe",
    ):
        default = query_value(winreg.HKEY_LOCAL_MACHINE, path, "")
        if isinstance(default, str) and default and Path(default).is_file():
            return Path(default)
        folder = query_value(winreg.HKEY_LOCAL_MACHINE, path, "Path")
        if isinstance(folder, str) and folder:
            candidate = Path(folder) / "EXCEL.EXE"
            if candidate.is_file():
                return candidate
    return None


def check_host(probe: Probe) -> None:
    probe.section("Host")
    bits = struct.calcsize("P") * 8
    detail = f"Python {sys.version.split()[0]}; {bits}-bit; {platform.platform()}"
    if sys.platform != "win32":
        probe.result("Python host", "fail", detail, "xlvbesync is Windows-only.")
    else:
        probe.result("Python host", "ok", detail)

    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
    except Exception as exc:  # noqa: BLE001 - the check is whether the import works
        probe.result(
            "pywin32",
            "fail",
            str(exc),
            "Install pywin32 (pip install -e . from this repo). Without it Python cannot drive Excel.",
        )
    else:
        probe.pywin32 = True
        probe.result("pywin32", "ok", "win32com imports")

    try:
        import watchdog  # noqa: F401
    except Exception as exc:  # noqa: BLE001
        probe.result(
            "watchdog",
            "fail",
            str(exc),
            "Install watchdog. Exit 0 requires it, matching FileSystemWatcher in the PowerShell probe.",
        )
    else:
        probe.watchdog = True
        probe.result("watchdog", "ok", "imports")


def check_policy(probe: Probe) -> None:
    probe.section("AppLocker and WDAC")
    srp = r"SOFTWARE\Policies\Microsoft\Windows\SrpV2"
    try:
        collections = enum_subkeys(winreg.HKEY_LOCAL_MACHINE, srp)
        if collections is None:
            probe.result("AppLocker policy", "ok", "no SrpV2 policy key")
        else:
            shown = ", ".join(collections) if collections else "(empty)"
            detail = f"collections: {shown}"
            if "Script" in collections:
                rules = enum_subkeys(winreg.HKEY_LOCAL_MACHINE, srp + r"\Script") or []
                probe.result(
                    "AppLocker policy",
                    "warn",
                    f"{detail}; Script rules={len(rules)}",
                    "Script rules are present. They do not by themselves stop a Python process that is already running.",
                )
            else:
                probe.result("AppLocker policy", "ok", detail)
    except OSError as exc:
        probe.result("AppLocker policy", "warn", str(exc))

    safer = r"SOFTWARE\Policies\Microsoft\Windows\Safer\CodeIdentifiers"
    try:
        if enum_subkeys(winreg.HKEY_LOCAL_MACHINE, safer) is None:
            probe.result("SAFER CodeIdentifiers", "ok", "policy key not present")
        else:
            level = query_value(winreg.HKEY_LOCAL_MACHINE, safer, "DefaultLevel")
            if level is None or str(level) == "":
                probe.result(
                    "SAFER CodeIdentifiers",
                    "ok",
                    "policy key present, DefaultLevel not set",
                )
            else:
                probe.result("SAFER CodeIdentifiers", "warn", f"DefaultLevel={level}")
    except OSError as exc:
        probe.result("SAFER CodeIdentifiers", "warn", str(exc))

    check_device_guard(probe)


def check_device_guard(probe: Probe) -> None:
    """Read the same CIM class as the PowerShell probe. A warning does not fail the run."""
    command = (
        "$x = Get-CimInstance -Namespace root\\Microsoft\\Windows\\DeviceGuard "
        "-ClassName Win32_DeviceGuard | Select-Object -First 1; "
        "if ($null -eq $x) { 'NONE' } else { "
        "'{0}|{1}' -f $x.CodeIntegrityPolicyEnforcementStatus, "
        "$x.UsermodeCodeIntegrityPolicyEnforcementStatus }"
    )
    try:
        completed = subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-NonInteractive",
                "-Command",
                command,
            ],
            capture_output=True,
            text=True,
            errors="replace",
            timeout=15,
            check=False,
        )
    except subprocess.TimeoutExpired:
        probe.result("Device Guard / WDAC", "warn", "timed out after 15s")
        return
    except OSError as exc:
        probe.result("Device Guard / WDAC", "warn", str(exc))
        return

    text = (completed.stdout or "").strip().splitlines()
    payload = text[-1].strip() if text else ""
    if completed.returncode != 0 or not payload or payload == "NONE" or "|" not in payload:
        detail = (completed.stderr or payload or "no instance returned").strip()
        probe.result("Device Guard / WDAC", "warn", detail.splitlines()[-1][:300])
        return

    ci_raw, um_raw = payload.split("|", 1)

    def label(raw: str) -> str:
        try:
            return CI_LABELS.get(int(raw.strip()), raw.strip())
        except ValueError:
            return raw.strip()

    user_mode = label(um_raw)
    detail = f"code integrity={label(ci_raw)}; user-mode={user_mode}"
    if user_mode in ("Audit", "Enforced"):
        probe.result(
            "Device Guard / WDAC",
            "warn",
            detail,
            "User-mode code integrity is what constrains PowerShell. "
            "It does not by itself stop a Python process that is already running.",
        )
    else:
        probe.result("Device Guard / WDAC", "ok", detail)


def check_office(probe: Probe) -> None:
    probe.section("Office and Trust Center")
    excel = find_excel_exe()
    if excel is None:
        probe.result(
            "Excel installation",
            "fail",
            "excel.exe was not found via App Paths",
            "Desktop Excel has to be installed. Office on the web has no VBProject API.",
        )
    else:
        bits = []
        version = query_value(
            winreg.HKEY_LOCAL_MACHINE,
            r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
            "VersionToReport",
        )
        platform_name = query_value(
            winreg.HKEY_LOCAL_MACHINE,
            r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
            "Platform",
        )
        if version:
            bits.append(f"ClickToRun {version}")
        if platform_name:
            bits.append(f"platform {platform_name}")
        with contextlib.suppress(OSError):
            bits.append(exe_machine(excel))
        bits.append(str(excel))
        probe.result("Excel installation", "ok", "; ".join(bits))

    if enum_subkeys(winreg.HKEY_CLASSES_ROOT, "Excel.Application") is not None:
        probe.result("Excel.Application ProgID", "ok", "registered")
    else:
        probe.result(
            "Excel.Application ProgID",
            "fail",
            r"HKEY_CLASSES_ROOT\Excel.Application is missing",
            "COM activation of Excel will fail until the desktop application is registered.",
        )

    hives = (
        ("HKCU user", winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office"),
        ("HKCU policy", winreg.HKEY_CURRENT_USER, r"Software\Policies\Microsoft\Office"),
        ("HKLM policy", winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Policies\Microsoft\Office"),
    )
    access_lines: list[str] = []
    warning_lines: list[str] = []
    policy_off = False
    user_on = False
    user_off = False
    for version in office_versions():
        for label, root, base in hives:
            path = rf"{base}\{version}\Excel\Security"
            access = query_value(root, path, "AccessVBOM")
            if isinstance(access, int):
                access_lines.append(f"{label} Office {version} AccessVBOM={access}")
                if "policy" in label and access == 0:
                    policy_off = True
                if label == "HKCU user" and access == 1:
                    user_on = True
                if label == "HKCU user" and access == 0:
                    user_off = True
            warning = query_value(root, path, "VBAWarnings")
            if isinstance(warning, int):
                warning_lines.append(
                    f"{label} Office {version} VBAWarnings={warning} "
                    f"({VBA_WARNING_LABELS.get(warning, 'unrecognised')})"
                )

    if not access_lines:
        probe.result(
            "AccessVBOM registry",
            "warn",
            "setting not found for Office 14.0/15.0/16.0 or any other installed version",
            "Enable Excel, File, Options, Trust Center, Trust Center Settings, "
            "Macro Settings, Trust access to the VBA project object model. "
            "The live VBProject check below is definitive.",
        )
    elif policy_off:
        probe.result(
            "AccessVBOM registry",
            "fail",
            "; ".join(access_lines),
            "Policy AccessVBOM=0 wins over the user value and greys out the Trust Center checkbox. "
            "A script cannot turn that on.",
        )
    elif user_on:
        probe.result("AccessVBOM registry", "ok", "; ".join(access_lines))
    elif user_off:
        probe.result(
            "AccessVBOM registry",
            "fail",
            "; ".join(access_lines),
            "Turn on Trust access to the VBA project object model, then fully restart Excel.",
        )
    else:
        probe.result("AccessVBOM registry", "warn", "; ".join(access_lines))

    if not warning_lines:
        probe.result("VBAWarnings registry", "ok", "not set (Excel default)")
    else:
        disable_all = any("VBAWarnings=4" in line for line in warning_lines)
        probe.result(
            "VBAWarnings registry",
            "warn" if disable_all else "ok",
            "; ".join(warning_lines),
            "VBAWarnings=4 disables running macros. It is separate from AccessVBOM, "
            "which controls whether a port can edit them."
            if disable_all
            else "",
        )

    scratch = r"Software\XlvbesyncProbe"
    try:
        delete_key_tree(winreg.HKEY_CURRENT_USER, scratch)
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, scratch) as key:
            winreg.SetValueEx(key, "Probe", 0, winreg.REG_DWORD, 1)
        delete_key_tree(winreg.HKEY_CURRENT_USER, scratch)
        probe.result(
            "HKCU registry write",
            "ok",
            r"created and deleted HKCU\Software\XlvbesyncProbe (AccessVBOM was not changed)",
        )
    except OSError as exc:
        probe.result(
            "HKCU registry write",
            "warn",
            str(exc),
            "This only matters for turning AccessVBOM on from a script. "
            "An already-enabled setting does not need a write.",
        )


def check_filesystem(probe: Probe) -> None:
    probe.section("Filesystem")
    try:
        root = Path(tempfile.mkdtemp(prefix=PROBE_MARK))
        probe.temp_dir = root
        probe.result("Temp create/delete", "ok", str(root))
    except OSError as exc:
        probe.result(
            "Temp create/delete",
            "fail",
            str(exc),
            "The probe keeps throwaway workbooks in TEMP. Without that it cannot test inject or swap.",
        )
        return

    sample = root / "utf8.txt"
    try:
        payload = "caf\u00e9\r\n".encode("utf-8")
        sample.write_bytes(payload)
        raw = sample.read_bytes()
        if raw.startswith(b"\xef\xbb\xbf") or raw.decode("utf-8") != "caf\u00e9\r\n":
            raise OSError("round-trip did not preserve U+00E9 without a BOM")
        probe.result("UTF-8 no BOM", "ok", f"U+00E9 round-trip, {len(raw)} bytes, no BOM")
    except OSError as exc:
        probe.result(
            "UTF-8 no BOM",
            "fail",
            str(exc),
            "Repo files are UTF-8 with no BOM and CRLF endings.",
        )

    try:
        from xlvbesync.core.codec import decode_ansi, encode_ansi

        encoded, lossy = encode_ansi("\u00e9", strict=True)
        if lossy or decode_ansi(encoded) != "\u00e9":
            raise OSError("U+00E9 did not round-trip through the ANSI codec")
        try:
            encode_ansi("\U0001f600", strict=True)
        except UnicodeEncodeError:
            probe.result("cp1252 transcode", "ok", "U+00E9 round-trips; U+1F600 is rejected")
        else:
            probe.result(
                "cp1252 transcode",
                "fail",
                "U+1F600 was accepted",
                "Emoji must be reported rather than written as a question mark.",
            )
    except Exception as exc:  # noqa: BLE001 - codec or encode failure is the result
        probe.result(
            "cp1252 transcode",
            "fail",
            str(exc),
            "The VBE speaks the ANSI code page. xlvbesync transcodes and reports lossy characters.",
        )

    try:
        source = root / "replace-source.txt"
        dest = root / "replace-dest.txt"
        backup = dest.with_suffix(".txt.bak")
        source.write_text("new", encoding="utf-8")
        dest.write_text("old", encoding="utf-8")
        shutil.copy2(dest, backup)
        os.replace(source, dest)
        if dest.read_text(encoding="utf-8") != "new" or backup.read_text(encoding="utf-8") != "old":
            raise OSError("replace did not swap the contents")
        probe.result("Atomic file replace", "ok", "os.replace swapped contents and left a backup")
    except OSError as exc:
        probe.result(
            "Atomic file replace",
            "fail",
            str(exc),
            "An installed .xlam is replaced with os.replace after Excel releases the file.",
        )

    try:
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w") as archive:
            archive.writestr("customUI/customUI14.xml", "<customUI/>")
        with zipfile.ZipFile(buffer) as archive:
            if archive.read("customUI/customUI14.xml") != b"<customUI/>":
                raise OSError("customUI entry did not round-trip")
        probe.result("zipfile", "ok", "wrote and read customUI/customUI14.xml")
    except (OSError, zipfile.BadZipFile) as exc:
        probe.result("zipfile", "fail", str(exc), "Ribbon XML lives in the xlsx zip package.")

    try:
        digest = hashlib.sha256(b"xlvbesync").digest()
        if len(digest) != 32:
            raise OSError(f"digest length {len(digest)}")
        probe.result("SHA256", "ok", "in-process 32-byte digest")
    except (OSError, ValueError) as exc:
        probe.result("SHA256", "fail", str(exc), "Change detection hashes file contents.")


def close_workbook(workbook: Any, *, save: bool = False) -> None:
    with contextlib.suppress(Exception):
        workbook.Close(SaveChanges=save)


def close_owned_workbooks(app: Any) -> None:
    """Close workbooks on the probe's instance. Loaded add-ins are not in this count."""
    try:
        count = int(app.Workbooks.Count)
    except Exception:  # noqa: BLE001
        return
    for index in range(count, 0, -1):
        try:
            app.Workbooks.Item(index).Close(SaveChanges=False)
        except Exception:  # noqa: BLE001
            continue


def find_this_workbook(project: Any) -> Any | None:
    from xlvbesync.core.components import VBEXT_CT_DOCUMENT

    try:
        count = int(project.VBComponents.Count)
    except Exception:  # noqa: BLE001
        return None
    fallback = None
    for index in range(1, count + 1):
        try:
            item = project.VBComponents.Item(index)
            if int(item.Type) != VBEXT_CT_DOCUMENT:
                continue
            if str(item.Name) == "ThisWorkbook":
                return item
            if fallback is None:
                fallback = item
        except Exception:  # noqa: BLE001 - a component can disappear mid-loop
            continue
    return fallback


def run_macro(app: Any, workbook_name: str, function: str) -> int:
    # Application.Run cannot see a procedure that shares its module's name.
    # The module is modXlvProbe; the function name is the workbook's.
    return int(app.Run(f"'{workbook_name}'!{function}"))


def delete_if_present(path: Path) -> None:
    with contextlib.suppress(OSError):
        if path.is_file():
            path.unlink()


def test_unsaved(probe: Probe, app: Any, temp_dir: Path) -> Any | None:
    """Read, write, export, import, and edit ThisWorkbook. Returns the workbook to close."""
    from xlvbesync.core.components import VBEXT_CT_STD_MODULE, ComponentRef
    from xlvbesync.core.errors import ProjectProtectedError, VBOMAccessDeniedError
    from xlvbesync.core.mutate import create_empty_component, inject_component, remove_component
    from xlvbesync.core.vbproject import export_component, find_component, get_vbproject, read_code

    workbook = app.Workbooks.Add()
    try:
        project = get_vbproject(workbook)
        count = int(project.VBComponents.Count)
    except (VBOMAccessDeniedError, ProjectProtectedError) as exc:
        probe.result("VBProject read", "fail", exc.message, exc.remedy or "")
        return workbook
    except Exception as exc:  # noqa: BLE001
        probe.result(
            "VBProject read",
            "fail",
            describe_exc(exc),
            "Enable Trust access to the VBA project object model, then fully restart Excel. "
            "Policy AccessVBOM=0 cannot be overridden.",
        )
        return workbook

    probe.vbom_read = True
    probe.result(
        "VBProject read",
        "ok",
        f"VBComponents.Count={count} on a new unsaved workbook",
    )

    module_name = "XlvbesyncProbeMod"
    component = None
    try:
        component = create_empty_component(
            project, ComponentRef(module_name, VBEXT_CT_STD_MODULE)
        )
        component.CodeModule.AddFromString(function_body("XlvbesyncProbe", 1))
        body = read_code(component)
        if "XlvbesyncProbe" not in body:
            raise RuntimeError("read-back did not contain XlvbesyncProbe")
        line_count = int(component.CodeModule.CountOfLines)
        probe.vbom_write = True
        probe.result(
            "VBProject write",
            "ok",
            f"added {module_name}, read {line_count} line(s) back",
        )
    except Exception as exc:  # noqa: BLE001
        probe.result(
            "VBProject write",
            "fail",
            describe_exc(exc),
            "Trust access can be on for reading and still reject adding a module.",
        )
        probe.result("VBComponent export", "warn", "skipped because the write failed")
        probe.result("VBComponent import", "warn", "skipped because the write failed")
        component = None

    if probe.vbom_write and component is not None:
        export_path = temp_dir / f"{module_name}.bas"
        try:
            exported = export_component(component, export_path)
            probe.result("VBComponent export", "ok", f"{len(exported)} characters")
        except Exception as exc:  # noqa: BLE001
            probe.result(
                "VBComponent export",
                "fail",
                describe_exc(exc),
                "Export writes ANSI. xlvbesync transcodes that to UTF-8.",
            )
            probe.result("VBComponent import", "warn", "skipped because export failed")
            exported = ""
        if exported:
            try:
                remove_component(project, module_name)
                imported = inject_component(
                    project,
                    ComponentRef(module_name, VBEXT_CT_STD_MODULE),
                    exported,
                )
                if imported.action not in ("created", "updated"):
                    raise RuntimeError(imported.detail or imported.action)
                found = find_component(project, module_name)
                if found is None or "XlvbesyncProbe" not in read_code(found):
                    raise RuntimeError("imported module did not read back")
                remove_component(project, module_name)
                probe.import_ok = True
                probe.result(
                    "VBComponent import",
                    "ok",
                    "removed, imported, read back, removed again",
                )
            except Exception as exc:  # noqa: BLE001
                probe.result(
                    "VBComponent import",
                    "fail",
                    describe_exc(exc),
                    "Standard-module replace is remove-then-import. Import expects an ANSI file.",
                )

    try:
        document = find_this_workbook(project)
        if document is None:
            raise RuntimeError("no document module on the new workbook")
        module = document.CodeModule
        original = int(module.CountOfLines)
        module.AddFromString("' xlvbesync probe")
        if "xlvbesync probe" not in read_code(document):
            raise RuntimeError("document module did not accept the marker line")
        updated = int(module.CountOfLines)
        if updated > original:
            module.DeleteLines(original + 1, updated - original)
        if int(module.CountOfLines) != original:
            raise RuntimeError("document module line count was not restored")
        probe.document = True
        probe.result(
            "Document module edit",
            "ok",
            "ThisWorkbook AddFromString + DeleteLines restored the original line count",
        )
    except Exception as exc:  # noqa: BLE001
        probe.result(
            "Document module edit",
            "fail",
            describe_exc(exc),
            "Sheet and ThisWorkbook modules cannot be imported. They are edited in place.",
        )

    try:
        samples: list[float] = []
        for index in range(5):
            started = time.perf_counter()
            temp_name = f"XlvProbe{index}"
            temp_component = create_empty_component(
                project, ComponentRef(temp_name, VBEXT_CT_STD_MODULE)
            )
            temp_component.CodeModule.AddFromString(function_body(temp_name, index))
            remove_component(project, temp_name)
            samples.append((time.perf_counter() - started) * 1000)
        probe.timing_median = float(statistics.median(samples))
        shown = ", ".join(f"{sample:.1f}" for sample in samples)
        probe.result(
            "Inject cycle timing",
            "ok",
            f"median {probe.timing_median:.1f} ms over 5 add/write/remove cycles ({shown})",
        )
    except Exception as exc:  # noqa: BLE001
        probe.result("Inject cycle timing", "warn", describe_exc(exc))

    return workbook


def workbook_full_name(workbook: Any, expected: Path) -> None:
    from xlvbesync.core.excel import same_path

    full = str(workbook.FullName)
    if not same_path(full, expected):
        raise RuntimeError(f"opened {full}, expected {expected}")


def test_open_workbook(probe: Probe, app: Any, temp_dir: Path) -> None:
    from xlvbesync.core.addin import wait_for_unlock
    from xlvbesync.core.components import VBEXT_CT_STD_MODULE, ComponentRef
    from xlvbesync.core.excel import open_workbook
    from xlvbesync.core.mutate import create_empty_component, inject_component
    from xlvbesync.core.vbproject import get_vbproject

    path = temp_dir / "XlvProbeBook.xlsm"
    workbook = None
    started = time.perf_counter()
    try:
        workbook = app.Workbooks.Add()
        project = get_vbproject(workbook)
        module = create_empty_component(
            project, ComponentRef("modXlvProbe", VBEXT_CT_STD_MODULE)
        )
        module.CodeModule.AddFromString(function_body("XlvProbeBook", 1))
        if path.exists():
            path.unlink()
        workbook.SaveAs(str(path), FileFormat=XL_XLSM)
        close_workbook(workbook, save=False)
        workbook = None
        if not wait_for_unlock(path, 15):
            raise RuntimeError("XlvProbeBook.xlsm stayed locked after the initial save")

        workbook = open_workbook(app, path)
        workbook_full_name(workbook, path)
        project = get_vbproject(workbook)
        injected = inject_component(
            project,
            ComponentRef("modXlvProbe", VBEXT_CT_STD_MODULE),
            function_body("XlvProbeBook", 2),
        )
        if injected.action not in ("created", "updated"):
            raise RuntimeError(injected.detail or injected.action)
        live = run_macro(app, "XlvProbeBook.xlsm", "XlvProbeBook")
        if live != 2:
            raise RuntimeError(f"live Run returned {live}, expected 2")
        workbook.Save()
        close_workbook(workbook, save=False)
        workbook = None
        if not wait_for_unlock(path, 15):
            raise RuntimeError("workbook stayed locked after the injected save")

        workbook = open_workbook(app, path)
        workbook_full_name(workbook, path)
        persisted = run_macro(app, "XlvProbeBook.xlsm", "XlvProbeBook")
        if persisted != 2:
            raise RuntimeError(f"reopened Run returned {persisted}, expected 2")
        close_workbook(workbook, save=False)
        workbook = None
        elapsed = (time.perf_counter() - started) * 1000
        probe.open_inject = True
        probe.result(
            "Open workbook inject",
            "ok",
            f"live and reopened Run returned 2 in {elapsed:.1f} ms",
        )
    except Exception as exc:  # noqa: BLE001
        probe.result(
            "Open workbook inject",
            "fail",
            describe_exc(exc),
            "Live inject into an open saved workbook needs remove-then-import "
            "and Application.Run against that open file.",
        )
    finally:
        if workbook is not None:
            close_workbook(workbook, save=False)
        delete_if_present(path)


def cleanup_addin(app: Any, path: Path, stage: Path) -> None:
    from xlvbesync.core.addin import uninstall_and_deregister

    with contextlib.suppress(Exception):
        uninstall_and_deregister(app, path)
    with contextlib.suppress(Exception):
        uninstall_and_deregister(app, stage)
    for candidate in (
        path,
        stage,
        path.with_suffix(path.suffix + ".xlvbesync-bak"),
        path.with_suffix(path.suffix + ".xlvbesync-tmp"),
        path.with_name(f"~${path.name}"),
        stage.with_name(f"~${stage.name}"),
    ):
        delete_if_present(candidate)


def test_addin_swap(probe: Probe, app: Any, temp_dir: Path) -> None:
    from xlvbesync.core.addin import (
        force_install,
        is_file_locked,
        reload_addin,
        replace_file,
        unload_addin,
        wait_for_unlock,
    )
    from xlvbesync.core.components import VBEXT_CT_STD_MODULE, ComponentRef
    from xlvbesync.core.excel import app_key, find_workbook, open_workbook, same_path
    from xlvbesync.core.mutate import create_empty_component, inject_component
    from xlvbesync.core.vbproject import get_vbproject

    path = temp_dir / "XlvProbeAddin.xlam"
    stage = temp_dir / "XlvProbeAddin.xlvbesync-stage.xlam"
    workbook = None
    # AddIns.Add returns 0x800A03EC when this instance has no workbook open.
    # The unsaved and .xlsm checks close theirs, so hold a blank one for the swap.
    holder = None
    started = time.perf_counter()
    try:
        holder = app.Workbooks.Add()
        workbook = app.Workbooks.Add()
        project = get_vbproject(workbook)
        module = create_empty_component(
            project, ComponentRef("modXlvProbe", VBEXT_CT_STD_MODULE)
        )
        module.CodeModule.AddFromString(function_body("XlvProbeAddin", 1))
        # IsAddin before SaveAs 55 produces a file Excel will not load.
        # Save the add-in format while it is still a workbook, then mark it.
        if path.exists():
            path.unlink()
        workbook.SaveAs(str(path), FileFormat=XL_XLAM)
        workbook.IsAddin = True
        workbook.Save()
        close_workbook(workbook, save=False)
        workbook = None
        if not wait_for_unlock(path, 15):
            raise RuntimeError("XlvProbeAddin.xlam stayed locked after the initial save")

        if not force_install(app, path):
            raise RuntimeError("force_install returned without loading the add-in")
        loaded = find_workbook(app, path)
        if loaded is None:
            raise RuntimeError("add-in is marked installed but the workbook is not open")
        full = str(loaded.FullName)
        if not same_path(full, path):
            raise RuntimeError(f"loaded from {full}, expected {path}")
        initial = run_macro(app, path.name, "XlvProbeAddin")
        if initial != 1:
            raise RuntimeError(f"installed Run returned {initial}, expected 1")
        if not is_file_locked(path):
            raise RuntimeError("installed add-in is not locking the file")

        shutil.copy2(path, stage)
        workbook = open_workbook(app, stage)
        project = get_vbproject(workbook)
        injected = inject_component(
            project,
            ComponentRef("modXlvProbe", VBEXT_CT_STD_MODULE),
            function_body("XlvProbeAddin", 2),
        )
        if injected.action not in ("created", "updated"):
            raise RuntimeError(injected.detail or injected.action)
        workbook.Save()
        close_workbook(workbook, save=False)
        workbook = None
        # Opening the staged xlam can register it. Drop that before the swap.
        from xlvbesync.core.addin import uninstall_and_deregister

        uninstall_and_deregister(app, stage)
        if not wait_for_unlock(stage, 15):
            raise RuntimeError("staged add-in stayed locked after inject")

        hosts = unload_addin(app, path)
        handle = None
        for instance, item in hosts:
            if app_key(instance) == app_key(app):
                handle = item
                break
        if handle is None and hosts:
            handle = hosts[0][1]
        replace_file(stage, path)
        reload_addin(app, path, handle)
        loaded = find_workbook(app, path)
        if loaded is None or not same_path(str(loaded.FullName), path):
            actual = str(loaded.FullName) if loaded is not None else "nowhere"
            raise RuntimeError(f"reloaded from {actual}, expected {path}")
        swapped = run_macro(app, path.name, "XlvProbeAddin")
        if swapped != 2:
            raise RuntimeError(f"swapped Run returned {swapped}, expected 2")
        elapsed = (time.perf_counter() - started) * 1000
        probe.addin_swap = True
        probe.result(
            "xlam unload-and-swap",
            "ok",
            f"installed, locked, swapped, Run returned 2 in {elapsed:.1f} ms",
        )
    except Exception as exc:  # noqa: BLE001
        probe.result(
            "xlam unload-and-swap",
            "fail",
            describe_exc(exc),
            "An installed .xlam stays locked until it is uninstalled from every Excel, "
            "and Installed=False returns before the file handle drops.",
        )
    finally:
        if workbook is not None:
            close_workbook(workbook, save=False)
        if holder is not None:
            close_workbook(holder, save=False)
        cleanup_addin(app, path, stage)


def test_excel(probe: Probe) -> None:
    probe.section("Excel automation")
    if not probe.pywin32:
        probe.result(
            "Excel.Application create",
            "fail",
            "skipped because win32com did not import",
        )
        return
    if probe.temp_dir is None:
        probe.result("Excel.Application create", "fail", "temp directory is not available")
        return
    if sys.platform != "win32":
        probe.result("Excel.Application create", "fail", "not Windows")
        return

    from xlvbesync.core.errors import ExcelNotRunningError
    from xlvbesync.core.excel import (
        attach_excel,
        com_apartment,
        launch_excel,
        message_filter,
        quiet_excel,
    )

    removed = scrub_probe_registrations()
    if removed:
        probe.result(
            "Probe add-in registry",
            "ok",
            f"removed {removed} stale probe registration(s) before Excel started",
        )

    try:
        with com_apartment():
            attached = attach_excel()
            try:
                version = str(attached.Version)
                count = int(attached.Workbooks.Count)
            except Exception as exc:  # noqa: BLE001
                probe.result("Attach to running Excel", "fail", describe_exc(exc))
            else:
                probe.result(
                    "Attach to running Excel",
                    "ok",
                    f"Excel {version}; {count} workbook(s) in the ROT instance",
                )
            attached = None
    except ExcelNotRunningError:
        probe.result(
            "Attach to running Excel",
            "warn",
            "not running",
            "The probe starts its own hidden Excel. This only means none was already open.",
        )
    except Exception as exc:  # noqa: BLE001
        probe.result(
            "Attach to running Excel",
            "fail",
            describe_exc(exc),
            "GetActiveObject binds the Running Object Table instance. The probe does not quit it.",
        )

    before = excel_pids()
    app: Any = None
    owned: set[int] = set()
    try:
        with com_apartment(), message_filter():
            try:
                app = launch_excel(visible=False)
            except Exception as exc:  # noqa: BLE001
                owned = excel_pids() - before
                probe.result(
                    "Excel.Application create",
                    "fail",
                    describe_exc(exc),
                    "Desktop Excel has to be installed and its ProgID registered.",
                )
                return
            owned = owned_pids(app, before)
            if not owned:
                probe.result(
                    "Excel.Application create",
                    "fail",
                    "launch_excel did not start a new process, so this probe will not quit Excel",
                )
                app = None
                gc.collect()
                return

            probe.excel = True
            try:
                probe.excel_version = str(app.Version)
            except Exception:  # noqa: BLE001
                probe.excel_version = None
            pid_text = ", ".join(str(pid) for pid in sorted(owned))
            probe.result(
                "Excel.Application create",
                "ok",
                f"Excel {probe.excel_version or '?'}; PID {pid_text}",
            )

            previous_security = None
            try:
                with quiet_excel(app):
                    try:
                        previous_security = app.AutomationSecurity
                    except Exception:  # noqa: BLE001
                        previous_security = None
                    try:
                        app.AutomationSecurity = MSO_AUTOMATION_SECURITY_LOW
                    except Exception as exc:  # noqa: BLE001
                        probe.result(
                            "AutomationSecurity",
                            "warn",
                            describe_exc(exc),
                            "Application.Run needs macros enabled on this instance when VBAWarnings is unset.",
                        )
                    workbook = None
                    try:
                        workbook = test_unsaved(probe, app, probe.temp_dir)
                        if workbook is not None:
                            close_workbook(workbook, save=False)
                            workbook = None
                        if probe.vbom_write:
                            test_open_workbook(probe, app, probe.temp_dir)
                            test_addin_swap(probe, app, probe.temp_dir)
                            test_webview_host(probe, app)
                        else:
                            probe.result(
                                "Open workbook inject",
                                "warn",
                                "skipped because VBProject write failed",
                            )
                            probe.result(
                                "xlam unload-and-swap",
                                "warn",
                                "skipped because VBProject write failed",
                            )
                            test_webview_host(probe, None)
                    finally:
                        if workbook is not None:
                            close_workbook(workbook, save=False)
                        if previous_security is not None:
                            with contextlib.suppress(Exception):
                                app.AutomationSecurity = previous_security
                        close_owned_workbooks(app)
            finally:
                with contextlib.suppress(Exception):
                    app.DisplayAlerts = False
                    app.Quit()
                app = None
                gc.collect()
                gc.collect()
    finally:
        stop_owned(probe, owned)
        extra = (probe.excel_version,) if probe.excel_version else ()
        # Quit writes the add-in list back from memory, so count what that
        # rewrite put back and delete it. A second pass must find nothing.
        removed = scrub_probe_registrations(extra)
        leftover = scrub_probe_registrations(extra)
        if leftover:
            probe.result(
                "Probe add-in registry",
                "warn",
                f"removed {removed}, but {leftover} probe registration(s) could not be deleted",
                "Delete OPEN values and Add-in Manager names under "
                r"HKCU\Software\Microsoft\Office\<version>\Excel whose path contains xlvbesync-probe-.",
            )
        else:
            probe.result(
                "Probe add-in registry",
                "ok",
                f"removed {removed} probe registration(s) rewritten on quit; none left",
            )


def test_cscript(probe: Probe) -> None:
    probe.section("cscript fallback")
    system_root = os.environ.get("SystemRoot", r"C:\Windows")
    cscript = Path(system_root) / "System32" / "cscript.exe"
    if not cscript.is_file():
        probe.result("cscript.exe", "fail", r"System32\cscript.exe is missing")
        return
    if probe.excel and probe.vbom_read and probe.vbom_write:
        probe.result(
            "cscript.exe",
            "ok",
            "present; VBProject probe skipped because Python COM write succeeded",
        )
        return
    if probe.temp_dir is None:
        probe.result(
            "cscript VBProject",
            "fail",
            "temp directory is not available, so the VBScript probe was not written",
        )
        return

    vbs_path = probe.temp_dir / "probe.vbs"
    vbs_path.write_text(CSCRIPT_VBS, encoding="ascii")
    probe.line(".. Running cscript VBProject probe (killed if it runs past 20s).")
    before = excel_pids()
    try:
        completed = subprocess.run(
            [str(cscript), "//NoLogo", "//B", str(vbs_path)],
            capture_output=True,
            text=True,
            errors="replace",
            timeout=20,
            check=False,
        )
    except subprocess.TimeoutExpired:
        probe.result(
            "cscript VBProject",
            "warn",
            "still running after 20s; killed",
            "A modal Excel dialog can stall cscript the same way it stalls Python.",
        )
        completed = None
    except OSError as exc:
        probe.result(
            "cscript VBProject",
            "fail",
            str(exc),
            "cscript.exe is present but could not be started. AppLocker often blocks it.",
        )
        completed = None

    if completed is not None:
        output = f"{completed.stdout}\n{completed.stderr}".strip()
        if "VBOM_OK" in output:
            probe.cscript_write = True
            probe.result("cscript VBProject", "ok", " ".join(output.split()))
        else:
            probe.result(
                "cscript VBProject",
                "fail",
                " ".join(output.split()) or f"exit {completed.returncode}",
                "If both Python and cscript are refused, nothing outside Excel can edit the VBA project.",
            )

    leaked = excel_pids() - before
    if leaked:
        for pid in sorted(leaked):
            with contextlib.suppress(OSError, subprocess.SubprocessError):
                subprocess.run(
                    ["taskkill", "/PID", str(pid), "/F"],
                    capture_output=True,
                    timeout=15,
                    check=False,
                )
        probe.result(
            "cscript Excel cleanup",
            "warn",
            f"Stopped Excel PID {', '.join(str(pid) for pid in sorted(leaked))}, "
            "started by the cscript probe.",
        )


WEBVIEW_CLIENT = "{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
WEBVIEW_MARKER = "XlvProbeWeb-42"
SQLITE_ROWS = 30
VBA_WEB_MODULE = r"""
Public Function XlvProbeWebRoundTrip(ByVal text As String) As String
    On Error GoTo Fail
    On Error Resume Next
    frmXlvProbeWeb.StartUpPosition = 0
    frmXlvProbeWeb.Left = -2000
    frmXlvProbeWeb.Top = -2000
    On Error GoTo Fail
    frmXlvProbeWeb.Show 0
    Dim browser As Object
    Set browser = frmXlvProbeWeb.Controls("Web")
    On Error Resume Next
    browser.Silent = True
    On Error GoTo Fail
    browser.Navigate "about:blank"
    Dim started As Single
    started = Timer
    Do While browser.ReadyState <> 4
        If (Timer - started) > 10 Then Err.Raise 1001, , "browser did not become ready"
        DoEvents
    Loop
    browser.Document.Open
    browser.Document.Write "<html><body><p id=""p""></p></body></html>"
    browser.Document.Close
    browser.Document.parentWindow.execScript _
        "document.getElementById('p').textContent = '" & Replace(text, "'", "") & "';", "JavaScript"
    XlvProbeWebRoundTrip = CStr(browser.Document.getElementById("p").innerText)
    Unload frmXlvProbeWeb
    Exit Function
Fail:
    Dim description As String
    description = Err.Description
    On Error Resume Next
    Unload frmXlvProbeWeb
    Err.Raise 1002, "XlvProbeWebRoundTrip", description
End Function
""".strip("\n")


def webview_bundle() -> Path:
    return Path(__file__).resolve().parent / "webview2"


def webview_runtime() -> str | None:
    """Evergreen WebView2 version, if the runtime is installed."""
    keys = (
        rf"SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{WEBVIEW_CLIENT}",
        rf"SOFTWARE\Microsoft\EdgeUpdate\Clients\{WEBVIEW_CLIENT}",
    )
    version = None
    for subkey in keys:
        value = query_value(winreg.HKEY_LOCAL_MACHINE, subkey, "pv")
        if isinstance(value, str) and value and version is None:
            version = value
    roots = []
    program_files_x86 = os.environ.get("ProgramFiles(x86)")
    program_files = os.environ.get("ProgramFiles")
    for folder in (program_files_x86, program_files):
        if folder:
            roots.append(Path(folder) / "Microsoft" / "EdgeWebView" / "Application")
    for root in roots:
        if not root.is_dir():
            continue
        for child in root.iterdir():
            if (child / "msedgewebview2.exe").is_file():
                return version or child.name
    return version


def compile_webview_host(probe: Probe) -> Path | None:
    """Compile the shared C# host into the probe temp directory."""
    if probe.temp_dir is None:
        probe.result("WebView2 form", "fail", "temp directory is not available")
        return None
    bundle = webview_bundle()
    source = bundle / "XlvProbeWebView.cs"
    managed = bundle / "lib" / "net462"
    bits = struct.calcsize("P") * 8
    arch = "win-x64" if bits == 64 else "win-x86"
    framework = "Framework64" if bits == 64 else "Framework"
    csc = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Microsoft.NET" / framework / "v4.0.30319" / "csc.exe"
    loader = bundle / "runtimes" / arch / "native" / "WebView2Loader.dll"
    core = managed / "Microsoft.Web.WebView2.Core.dll"
    winforms = managed / "Microsoft.Web.WebView2.WinForms.dll"
    missing = [path.name for path in (source, csc, loader, core, winforms) if not path.is_file()]
    if missing:
        probe.result(
            "WebView2 form",
            "fail",
            "missing " + ", ".join(missing),
            "The probe compiles scripts\\webview2\\XlvProbeWebView.cs with the .NET Framework csc.exe.",
        )
        return None

    work = probe.temp_dir / "webview-host"
    work.mkdir(parents=True, exist_ok=True)
    for dll in (core, winforms, loader):
        shutil.copy2(dll, work / dll.name)
    exe = work / "XlvProbeWebView.exe"
    completed = subprocess.run(
        [
            str(csc),
            "/nologo",
            "/target:exe",
            f"/out:{exe}",
            "/r:System.Windows.Forms.dll",
            "/r:System.Drawing.dll",
            f"/r:{work / core.name}",
            f"/r:{work / winforms.name}",
            str(source),
        ],
        capture_output=True,
        text=True,
        errors="replace",
        timeout=60,
        check=False,
    )
    if completed.returncode != 0 or not exe.is_file():
        detail = (completed.stdout + "\n" + completed.stderr).strip()
        probe.result(
            "WebView2 form",
            "fail",
            " ".join(detail.split())[:500] or f"csc exit {completed.returncode}",
            "csc.exe has to be able to compile a WinForms program that references the vendored WebView2 assemblies.",
        )
        return None
    return exe


def run_webview_host(probe: Probe, marker: str) -> None:
    exe = compile_webview_host(probe)
    if exe is None:
        return
    user_data = exe.parent / "userdata"
    user_data.mkdir(parents=True, exist_ok=True)
    try:
        completed = subprocess.run(
            [str(exe), marker, str(user_data)],
            capture_output=True,
            text=True,
            errors="replace",
            timeout=25,
            check=False,
        )
    except subprocess.TimeoutExpired:
        probe.result(
            "WebView2 form",
            "fail",
            "helper still running after 25s",
            "A modal dialog in the WebView2 window can stall the helper the same way Excel can.",
        )
        return
    output = completed.stdout.strip()
    prefix = "WEBVIEW_OK "
    if completed.returncode == 0 and output.startswith(prefix) and output[len(prefix):] == marker:
        probe.webview = True
        probe.result(
            "WebView2 form",
            "ok",
            "JavaScript received the Excel cell and posted the same text back",
        )
        return
    detail = " ".join(f"{output}\n{completed.stderr}".split())[:500]
    probe.result(
        "WebView2 form",
        "fail",
        detail or f"exit {completed.returncode}",
        "Install the Microsoft Edge WebView2 Runtime. The host assemblies travel with this script; the runtime does not.",
    )


def test_vba_webbrowser(probe: Probe, app: Any, marker: str) -> None:
    """UserForm plus the IE WebBrowser control. This does not make the run ready."""
    from xlvbesync.core.components import VBEXT_CT_MS_FORM, VBEXT_CT_STD_MODULE, ComponentRef
    from xlvbesync.core.mutate import create_empty_component, remove_component
    from xlvbesync.core.vbproject import get_vbproject

    workbook = None
    project = None
    try:
        workbook = app.Workbooks.Add()
        project = get_vbproject(workbook)
        form = create_empty_component(
            project, ComponentRef("frmXlvProbeWeb", VBEXT_CT_MS_FORM)
        )
        control = form.Designer.Controls.Add("Shell.Explorer.2")
        control.Name = "Web"
        module = create_empty_component(
            project, ComponentRef("modXlvProbeWeb", VBEXT_CT_STD_MODULE)
        )
        module.CodeModule.AddFromString(VBA_WEB_MODULE.replace("\n", "\r\n"))
        got = str(app.Run("XlvProbeWebRoundTrip", marker))
        if got != marker:
            raise RuntimeError(f"VBA browser returned {got!r}")
        probe.result(
            "VBA WebBrowser form",
            "ok",
            "Shell.Explorer ran script that placed the Excel value in the document",
        )
    except Exception as exc:  # noqa: BLE001
        probe.result(
            "VBA WebBrowser form",
            "warn",
            describe_exc(exc),
            "A VBA UserForm can host the old IE browser control only. WebView2 is not an ActiveX control.",
        )
    finally:
        if project is not None:
            with contextlib.suppress(Exception):
                remove_component(project, "modXlvProbeWeb")
            with contextlib.suppress(Exception):
                remove_component(project, "frmXlvProbeWeb")
        if workbook is not None:
            close_workbook(workbook, save=False)


def test_webview_host(probe: Probe, app: Any | None) -> None:
    probe.webview_checked = True
    probe.section("WebView form")
    version = webview_runtime()
    if version:
        probe.result("WebView2 runtime", "ok", f"Evergreen {version}")
    else:
        probe.result(
            "WebView2 runtime",
            "fail",
            "Evergreen runtime not found",
            "Install the Microsoft Edge WebView2 Runtime. A VBA UserForm cannot host WebView2.",
        )
    if app is None or not probe.vbom_write:
        probe.result(
            "WebView2 form",
            "warn",
            "skipped because VBProject write failed",
        )
        probe.result(
            "VBA WebBrowser form",
            "warn",
            "skipped because VBProject write failed",
        )
        return
    if not version:
        probe.result(
            "WebView2 form",
            "fail",
            "skipped because the WebView2 runtime is not installed",
            "Install the Microsoft Edge WebView2 Runtime.",
        )
    workbook = None
    try:
        if version:
            workbook = app.Workbooks.Add()
            sheet = workbook.Worksheets(1)
            sheet.Range("A1").Value = WEBVIEW_MARKER
            marker = str(sheet.Range("A1").Value)
            if marker != WEBVIEW_MARKER:
                raise RuntimeError(f"Excel read back {marker!r}")
            close_workbook(workbook, save=False)
            workbook = None
            run_webview_host(probe, marker)
    except Exception as exc:  # noqa: BLE001
        probe.result(
            "WebView2 form",
            "fail",
            describe_exc(exc),
            "The helper receives the cell value as an argument and never attaches to Excel.",
        )
    finally:
        if workbook is not None:
            close_workbook(workbook, save=False)
    test_vba_webbrowser(probe, app, WEBVIEW_MARKER)


def sqlite_connect(path: Path):
    import sqlite3

    conn = sqlite3.connect(path, timeout=5, isolation_level=None)
    conn.execute("PRAGMA busy_timeout=5000")
    conn.execute("PRAGMA synchronous=FULL")
    return conn


def sqlite_setup(path: Path, mode: str) -> str:
    if path.exists():
        path.unlink()
    for suffix in ("-journal", "-wal", "-shm"):
        sidecar = Path(str(path) + suffix)
        if sidecar.exists():
            sidecar.unlink()
    conn = sqlite_connect(path)
    try:
        actual = str(conn.execute(f"PRAGMA journal_mode={mode}").fetchone()[0])
        conn.execute(
            "CREATE TABLE probe ("
            "writer TEXT NOT NULL, n INTEGER NOT NULL, PRIMARY KEY(writer, n))"
        )
        return actual
    finally:
        conn.close()


def sqlite_write_batch(path: Path, writer: str, count: int) -> None:
    conn = sqlite_connect(path)
    try:
        for n in range(1, count + 1):
            conn.execute("BEGIN IMMEDIATE")
            try:
                conn.execute(
                    "INSERT INTO probe(writer, n) VALUES (?, ?)",
                    (writer, n),
                )
                conn.execute("COMMIT")
            except Exception:
                with contextlib.suppress(Exception):
                    conn.execute("ROLLBACK")
                raise
    finally:
        conn.close()


def sqlite_verify(path: Path) -> tuple[int, int, int, str]:
    conn = sqlite_connect(path)
    try:
        total = int(conn.execute("SELECT COUNT(*) FROM probe").fetchone()[0])
        parents = int(
            conn.execute(
                "SELECT COUNT(*) FROM probe WHERE writer = 'parent'"
            ).fetchone()[0]
        )
        children = int(
            conn.execute(
                "SELECT COUNT(*) FROM probe WHERE writer = 'child'"
            ).fetchone()[0]
        )
        integrity = str(conn.execute("PRAGMA integrity_check").fetchone()[0])
        return total, parents, children, integrity
    finally:
        conn.close()


def sqlite_child(argv: list[str]) -> int:
    path = Path(argv[0])
    writer = argv[1]
    count = int(argv[2])
    sqlite_write_batch(path, writer, count)
    return 0


def network_roots() -> list[Path]:
    """Drive roots Windows already reports as remote. OneDrive is a local folder."""
    if sys.platform != "win32":
        return []
    get_drive_type = ctypes.windll.kernel32.GetDriveTypeW
    get_drive_type.argtypes = [ctypes.c_wchar_p]
    get_drive_type.restype = ctypes.c_uint
    roots: list[Path] = []
    for letter in "ABCDEFGHIJKLMNOPQRSTUVWXYZ":
        root = f"{letter}:\\"
        # 4 is DRIVE_REMOTE.
        if int(get_drive_type(root)) == 4:
            roots.append(Path(root))
    return roots


def run_sqlite_pair(path: Path, mode: str) -> str:
    actual = sqlite_setup(path, mode)
    if actual.casefold() != mode.casefold():
        raise RuntimeError(f"journal_mode={mode} kept {actual}")
    child = subprocess.Popen(
        [
            sys.executable,
            str(Path(__file__).resolve()),
            "--sqlite-child",
            str(path),
            "child",
            str(SQLITE_ROWS),
        ],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        errors="replace",
    )
    try:
        sqlite_write_batch(path, "parent", SQLITE_ROWS)
        stdout, stderr = child.communicate(timeout=60)
    except Exception:
        with contextlib.suppress(Exception):
            child.kill()
        child.communicate(timeout=10)
        raise
    if child.returncode != 0:
        detail = " ".join(f"{stdout}\n{stderr}".split())
        raise RuntimeError(detail or f"child exit {child.returncode}")
    total, parents, children, integrity = sqlite_verify(path)
    expected = SQLITE_ROWS
    if total != expected * 2 or parents != expected or children != expected or integrity != "ok":
        raise RuntimeError(
            f"rows={total} parent={parents} child={children} integrity={integrity}"
        )
    return actual


def test_sqlite_share(probe: Probe) -> None:
    """DELETE-mode writers on a mapped network drive. No share is created."""
    roots = network_roots()
    if not roots:
        probe.result(
            "SQLite network share",
            "warn",
            "no writable network drive is mapped, so share locking was not exercised",
        )
        return

    last_error = "no mapped drive accepted a probe folder"
    for root in roots:
        folder = root / f"xlvbesync-probe-{os.urandom(4).hex()}"
        try:
            folder.mkdir()
        except OSError as exc:
            last_error = f"{root} {exc}"
            continue
        try:
            wal_path = folder / "probe-wal.db"
            try:
                wal_kept = sqlite_setup(wal_path, "WAL")
            except Exception as exc:  # noqa: BLE001
                wal_kept = str(exc)
            path = folder / "probe-delete.db"
            run_sqlite_pair(path, "DELETE")
            probe.sqlite_share_ok = True
            probe.result(
                "SQLite network share",
                "ok",
                f"{root} DELETE writers committed; WAL request kept {wal_kept}",
            )
            return
        except Exception as exc:  # noqa: BLE001
            last_error = f"{root} {exc}"
            probe.sqlite_share_failed = True
            probe.result(
                "SQLite network share",
                "fail",
                last_error,
                "On a share use the DELETE journal, a busy timeout, and short transactions. WAL needs shared memory.",
            )
            return
        finally:
            shutil.rmtree(folder, ignore_errors=True)

    probe.result(
        "SQLite network share",
        "warn",
        last_error,
    )


def test_sqlite(probe: Probe) -> None:
    probe.section("SQLite")
    if probe.temp_dir is None:
        probe.result("SQLite local", "fail", "temp directory is not available")
        probe.result("SQLite network share", "warn", "skipped because temp is not available")
        return
    try:
        import sqlite3

        probe.result("SQLite library", "ok", f"stdlib sqlite3 {sqlite3.sqlite_version}")
    except Exception as exc:  # noqa: BLE001
        probe.result(
            "SQLite library",
            "fail",
            str(exc),
            "Python's sqlite3 module is part of the standard library.",
        )
        return

    local_ok = True
    for mode in ("WAL", "DELETE"):
        path = probe.temp_dir / f"probe-{mode.lower()}.db"
        try:
            run_sqlite_pair(path, mode)
            probe.result(
                f"SQLite local {mode}",
                "ok",
                f"two processes inserted {SQLITE_ROWS} rows each; integrity_check ok",
            )
        except Exception as exc:  # noqa: BLE001
            local_ok = False
            probe.result(
                f"SQLite local {mode}",
                "fail",
                str(exc),
                "Each process opens the same file. WAL is for a local disk; DELETE is the share mode.",
            )
    probe.sqlite_local = local_ok
    test_sqlite_share(probe)


def write_verdict(probe: Probe, code: int) -> None:
    probe.section("Verdict")
    timing = ""
    if probe.timing_median is not None:
        timing = f" Measured median add/write/remove cycle: {probe.timing_median:.1f} ms."
    if code == 0:
        share = ""
        if probe.sqlite_share_ok:
            share = " The same DELETE round also passed on a mapped network drive."
        elif not probe.sqlite_share_failed:
            share = " No writable network drive was mapped, so share locking was not exercised."
        probe.line("STATUS ready exit=0")
        probe.line(
            "Python can do live extract and inject on this PC, including injection "
            "into an already-open workbook and an installed .xlam unload-and-swap. "
            "A form can pass an Excel value into JavaScript and get it back. "
            "SQLite can take concurrent writers on a local disk; on a share use one "
            ".db, the DELETE journal, a busy timeout, and short transactions, with "
            f"each Excel session opening the file itself.{share} "
            f"pywin32 and watchdog are available, so the current xlvbesync watcher "
            f"can run here.{timing}"
        )
    elif code == 1:
        gaps: list[str] = []
        if not probe.pywin32:
            gaps.append("pywin32")
        if not probe.watchdog:
            gaps.append("watchdog (poll about once a second instead)")
        if not probe.import_ok:
            gaps.append("VBComponent.Import (standard-module replace is remove-then-import)")
        if not probe.document:
            gaps.append("document-module in-place edit")
        if not probe.open_inject:
            gaps.append("open-workbook inject")
        if not probe.addin_swap:
            gaps.append("xlam unload-and-swap")
        if not probe.webview:
            gaps.append("WebView2 form")
        if not probe.sqlite_local:
            gaps.append("SQLite local concurrency")
        if probe.sqlite_share_failed:
            gaps.append("SQLite on the network share")
        probe.line("STATUS degraded exit=1")
        probe.line(f"Live VBProject write works.{timing} Missing: {'; '.join(gaps)}.")
    elif code == 3:
        probe.line("STATUS cscript exit=3")
        probe.line(
            "Python cannot drive Excel COM here. cscript.exe can create Excel and "
            "write a standard module, so a fallback would be VBScript rather than Python."
        )
    else:
        probe.line("STATUS blocked exit=2")
        probe.line(
            "VBProject automation is blocked from both Python and cscript. "
            "Office.js and Office Scripts cannot edit VBA either. The usual cause "
            "is Trust Center or policy AccessVBOM left off."
        )
    probe.line("")
    probe.line("Paste this whole report back. It does not include workbook contents.")


def write_report(probe: Probe) -> Path:
    text = "\r\n".join(probe.lines) + "\r\n"
    data = text.encode("utf-8")
    candidates = [Path(__file__).resolve().parent / REPORT_NAME]
    if probe.temp_dir is not None:
        candidates.append(probe.temp_dir / REPORT_NAME)
    candidates.append(Path(tempfile.gettempdir()) / REPORT_NAME)
    last_error: OSError | None = None
    for path in candidates:
        try:
            path.write_bytes(data)
            return path
        except OSError as exc:
            last_error = exc
    raise OSError(f"could not write the report: {last_error}")


def remove_temp(probe: Probe) -> None:
    path = probe.temp_dir
    if path is None or not path.exists():
        return
    deadline = time.monotonic() + 3
    last: OSError | None = None
    while time.monotonic() < deadline:
        try:
            shutil.rmtree(path)
            return
        except OSError as exc:
            last = exc
            time.sleep(0.3)
    probe.result(
        "Temp cleanup",
        "warn",
        str(last) if last else str(path),
        "Delete the xlvbesync-probe folder under TEMP if it is still there.",
    )


def main() -> int:
    probe = Probe()
    probe.line("xlvbesync Python capability probe")
    probe.line(
        "Starts a hidden Excel of its own. Throwaway workbooks stay in TEMP and "
        "are deleted. Does not save or quit an Excel that was already open."
    )
    probe.line("If this hangs, Excel has a modal dialog open. Press Esc there, or Ctrl+C here.")

    check_host(probe)
    check_policy(probe)
    check_office(probe)
    check_filesystem(probe)
    test_sqlite(probe)
    try:
        test_excel(probe)
        test_cscript(probe)
    finally:
        # Quit rewrites the add-in list from memory. Scrub again after that,
        # and after cscript in case it started Excel.
        scrub_probe_registrations(
            (probe.excel_version,) if probe.excel_version else ()
        )
    if not probe.webview_checked:
        test_webview_host(probe, None)

    code = probe.exit_code()
    write_verdict(probe, code)
    remove_temp(probe)
    try:
        report = write_report(probe)
    except OSError as exc:
        probe.line(f"Could not write the report: {exc}")
        return code
    probe.line("")
    probe.line(f"Report written to {report}")
    # The path line is part of the report. Write once more so the file includes it.
    try:
        report.write_bytes(("\r\n".join(probe.lines) + "\r\n").encode("utf-8"))
    except OSError as exc:
        probe.line(f"Could not rewrite the report with its path: {exc}")
    return code


if __name__ == "__main__":
    if len(sys.argv) >= 2 and sys.argv[1] == "--sqlite-child":
        try:
            raise SystemExit(sqlite_child(sys.argv[2:]))
        except SystemExit:
            raise
        except Exception as exc:  # noqa: BLE001
            print(str(exc), file=sys.stderr)
            raise SystemExit(1)
    sys.exit(main())
