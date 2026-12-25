using Office = Microsoft.Office.Core;

namespace MSOPx.AddIn
{
    public partial class ThisAddIn
    {
        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            // In the process of Project .NET offers SSL 3 and TLS 1.0 only. SystemDefault has no effect there.
            System.Net.ServicePointManager.SecurityProtocol = System.Net.SecurityProtocolType.Tls12;
            Log.Write("Start MSOPx " + Log.Version + ", Project " + Application.Build + ", " + System.Environment.OSVersion);
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
        }

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new MainRibbon();
        }

        #region VSTO generated code

        /// <summary>
        /// Required method for designer support. Do not modify with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}
