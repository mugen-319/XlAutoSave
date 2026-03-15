using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;
using Microsoft.Office.Tools.Excel;
using XlAutoSave.Core.AutoSave;
using XlAutoSave.Ui;

namespace XlAutoSave
{
    public partial class ThisAddIn
    {
        public AutoSaveFacade AutoSaveFacade { get; private set; }

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            AutoSaveFacade = new AutoSaveFacade(this.Application);
            AutoSaveFacade.Initialize();
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            AutoSaveFacade?.Shutdown();
        }

        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new AutoSaveRibbon();
        }

        #region VSTO で生成されたコード

        /// <summary>
        /// デザイナーのサポートに必要なメソッドです。
        /// コード エディターで変更しないでください。
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        
        #endregion
    }
}
