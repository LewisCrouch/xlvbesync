// Short-lived WebView2 host for the capability probe.
// Compiled by csc.exe. Prints "WEBVIEW_OK <value>" when JavaScript receives
// the Excel value and posts that same text back.

using System;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace XlvProbeWebView
{
    internal sealed class ProbeForm : Form
    {
        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }
    }

    internal static class Program
    {
        private const string Page =
            "<!DOCTYPE html><html><head><meta charset=\"utf-8\"></head><body>" +
            "<script>" +
            "window.chrome.webview.addEventListener('message', function (ev) {" +
            "  var text = String(ev.data);" +
            "  document.body.textContent = text;" +
            "  window.chrome.webview.postMessage(text);" +
            "});" +
            "</script></body></html>";

        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.Error.WriteLine("usage: XlvProbeWebView.exe <value> <userDataFolder>");
                return 2;
            }

            string expected = args[0];
            string userData = args[1];
            System.IO.Directory.CreateDirectory(userData);

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            string got = null;
            Exception failure = null;
            bool timedOut = false;

            ProbeForm form = new ProbeForm();
            form.StartPosition = FormStartPosition.Manual;
            form.Location = new Point(-32000, -32000);
            form.ClientSize = new Size(320, 200);
            form.ShowInTaskbar = false;
            form.FormBorderStyle = FormBorderStyle.FixedToolWindow;
            form.Text = "xlvbesync probe";

            WebView2 web = new WebView2();
            web.Dock = DockStyle.Fill;
            CoreWebView2CreationProperties props = new CoreWebView2CreationProperties();
            props.UserDataFolder = userData;
            web.CreationProperties = props;
            form.Controls.Add(web);

            Timer timer = new Timer();
            timer.Interval = 20000;
            timer.Tick += delegate
            {
                timer.Stop();
                timedOut = true;
                form.Close();
            };

            form.Shown += async delegate
            {
                try
                {
                    timer.Start();
                    await web.EnsureCoreWebView2Async(null);

                    TaskCompletionSource<bool> navigated = new TaskCompletionSource<bool>();
                    TaskCompletionSource<string> echoed = new TaskCompletionSource<string>();

                    EventHandler<CoreWebView2NavigationCompletedEventArgs> onNav = null;
                    onNav = delegate(object sender, CoreWebView2NavigationCompletedEventArgs navArgs)
                    {
                        web.CoreWebView2.NavigationCompleted -= onNav;
                        navigated.TrySetResult(navArgs.IsSuccess);
                    };
                    web.CoreWebView2.NavigationCompleted += onNav;
                    web.CoreWebView2.WebMessageReceived += delegate(object sender, CoreWebView2WebMessageReceivedEventArgs msg)
                    {
                        echoed.TrySetResult(msg.TryGetWebMessageAsString());
                    };

                    web.CoreWebView2.NavigateToString(Page);
                    bool navOk = await navigated.Task;
                    if (!navOk)
                    {
                        throw new InvalidOperationException("WebView2 navigation failed");
                    }

                    web.CoreWebView2.PostWebMessageAsString(expected);
                    Task finished = await Task.WhenAny(echoed.Task, Task.Delay(15000));
                    if (finished != echoed.Task)
                    {
                        throw new TimeoutException("JavaScript did not post the value back");
                    }
                    got = echoed.Task.Result;
                }
                catch (Exception ex)
                {
                    failure = ex;
                }
                finally
                {
                    timer.Stop();
                    form.Close();
                }
            };

            Application.Run(form);
            timer.Dispose();
            web.Dispose();

            if (timedOut && got == null && failure == null)
            {
                Console.Error.WriteLine("WebView2 form timed out");
                return 1;
            }
            if (failure != null)
            {
                Console.Error.WriteLine(failure.GetType().Name + ": " + failure.Message);
                return 1;
            }
            if (!string.Equals(got, expected, StringComparison.Ordinal))
            {
                Console.Error.WriteLine("mismatch: [" + got + "]");
                return 1;
            }

            Console.WriteLine("WEBVIEW_OK " + got);
            return 0;
        }
    }
}
