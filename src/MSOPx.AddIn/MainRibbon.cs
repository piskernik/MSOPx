using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using MSOPx.OpenProject;
using MSProject = Microsoft.Office.Interop.MSProject;
using Office = Microsoft.Office.Core;

namespace MSOPx.AddIn
{
    /// <summary>Ribbon callbacks. Office calls these by name from MainRibbon.xml.</summary>
    [ComVisible(true)]
    public class MainRibbon : Office.IRibbonExtensibility
    {
        private const string RibbonResource = "MSOPx.AddIn.MainRibbon.xml";

        public string GetCustomUI(string ribbonId)
        {
            using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(RibbonResource))
            {
                if (stream == null)
                {
                    throw new InvalidOperationException("Missing embedded resource: " + RibbonResource);
                }

                using (var reader = new StreamReader(stream))
                {
                    return reader.ReadToEnd();
                }
            }
        }

        /// <summary>Labels live in Resources.resx, keyed by control id.</summary>
        public string GetLabel(Office.IRibbonControl control) => Texts.Get(control.Id);

        public string GetScreentip(Office.IRibbonControl control) => Texts.Get(control.Id + "_Tip");

        public void OnConnectClick(Office.IRibbonControl control) => Run(project => Connect(project));

        public void OnSendClick(Office.IRibbonControl control) => Run(project =>
        {
            if (Compare(project, (settings, token) => new SyncDialog(project, settings, token)) == SyncDialog.PullFirstResult)
            {
                Pull(project);
            }
        });

        public void OnPullClick(Office.IRibbonControl control) => Run(Pull);

        public void OnResourcesClick(Office.IRibbonControl control) => Run(project => Compare(project,
            (settings, token) => new ResourceDialog(project, settings, token)));

        public void OnSettingsClick(Office.IRibbonControl control) => Run(project => Compare(project,
            (settings, token) => new SettingsDialog(project, settings)));

        public void OnOpenClick(Office.IRibbonControl control) => Run(project =>
        {
            ConnectionSettings settings = ConnectionSettings.Read(project);
            int? id = settings == null ? null : ProjectAdapter.SelectedWorkPackage(project, settings.Fields);
            if (id == null)
            {
                Show(Texts.Get("NothingToOpen"), MessageBoxIcon.Information);
                return;
            }

            Uri address;
            try
            {
                address = OpenProjectClient.WorkPackageUrl(settings.Url, id.Value);
            }
            catch (ArgumentException)
            {
                // Windows would start anything that a prepared plan names here.
                Show(Texts.Get("InvalidAddress"), MessageBoxIcon.Warning);
                return;
            }

            Process.Start(address.AbsoluteUri)?.Dispose();
        });

        private static void Pull(MSProject.Project project) => Compare(project, (settings, token) => project.Tasks.Count == 0
            ? new ImportDialog(project, settings, token)
            : (CompareDialog)new PullDialog(project, settings, token));

        private static bool Connect(MSProject.Project project)
        {
            using (var dialog = new ConnectDialog(project))
            {
                return dialog.ShowDialog(new ProjectWindow()) == DialogResult.OK;
            }
        }

        private static DialogResult Compare(MSProject.Project project, Func<ConnectionSettings, string, Form> create)
        {
            ConnectionSettings settings = ConnectionSettings.Read(project);
            string token = settings == null ? null : TokenStore.Read(settings.Url, settings.TokenKey);
            if (string.IsNullOrEmpty(token))
            {
                // Not connected yet, or the plan comes from another computer.
                if (!Connect(project))
                {
                    return DialogResult.Cancel;
                }

                settings = ConnectionSettings.Read(project);
                token = TokenStore.Read(settings.Url, settings.TokenKey);
            }
            else if (settings.TokenKey == null && DefaultConnection.Url == null)
            {
                // Connected with a version before 0.18.
                DefaultConnection.Url = settings.Url;
            }

            using (Form dialog = create(settings, token))
            {
                if (settings.Sync == null && !(dialog is SettingsDialog))
                {
                    // Guessing could overwrite what the user wanted to protect.
                    Show(Texts.Get("SettingsUnreadable"), MessageBoxIcon.Warning);
                    return DialogResult.Cancel;
                }

                return dialog.ShowDialog(new ProjectWindow());
            }
        }

        /// <summary>Office swallows exceptions from callbacks, so they are shown here.</summary>
        private static void Run(Action<MSProject.Project> action)
        {
            try
            {
                // Without it, awaits would continue on another thread. Project must be used on this one only.
                if (!(SynchronizationContext.Current is WindowsFormsSynchronizationContext))
                {
                    SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());
                }

                MSProject.Application application = Globals.ThisAddIn.Application;
                if (application.Projects.Count == 0)
                {
                    Show(Texts.Get("NoProjectOpen"), MessageBoxIcon.Information);
                    return;
                }

                action(application.ActiveProject);
            }
            catch (Exception error)
            {
                Log.Write(error);
                Show(error.Message, MessageBoxIcon.Error);
            }
        }

        private static void Show(string text, MessageBoxIcon icon) =>
            MessageBox.Show(new ProjectWindow(), text, "MSOPx", MessageBoxButtons.OK, icon);

        internal sealed class ProjectWindow : IWin32Window
        {
            private const int Invalidate = 0x0001, AllChildren = 0x0080, UpdateNow = 0x0100;

            public IntPtr Handle { get; } = Process.GetCurrentProcess().MainWindowHandle;

            /// <summary>Draws a window with all its parts at once. Windows would wait until the program is idle.</summary>
            public static void Redraw(IntPtr window) =>
                RedrawWindow(window, IntPtr.Zero, IntPtr.Zero, Invalidate | AllChildren | UpdateNow);

            [DllImport("user32.dll")]
            private static extern bool RedrawWindow(IntPtr window, IntPtr rectangle, IntPtr region, int flags);
        }
    }
}
