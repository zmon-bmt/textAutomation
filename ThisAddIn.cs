using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
//using System.Collections.Generic;
//using System.Linq;
//using System.Text;
//using System.Xml.Linq;
//using Word = Microsoft.Office.Interop.Word;
//using Office = Microsoft.Office.Core;
//using Microsoft.Office.Tools.Word;

//using System.Windows.Controls;

namespace TextAutomation
{
    public partial class ThisAddIn
    {
        //private FormatConfigControl myUserControl1;
        //private Microsoft.Office.Tools.CustomTaskPane myCustomTaskPane;
        //private UserControl myUserControl1;
        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            //CustomTaskPanes.Add(headingForm, "Quan ly tu dong");
            //myUserControl1 = new FormatConfigControl();
            //myCustomTaskPane = this.CustomTaskPanes.Add(myUserControl1, "Format Configuration");
            //myCustomTaskPane.Visible = true;
            //LogAllResources();
            ExtractJsonFromResources();

        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
        }
        private void LogAllResources()
        {
            string appDataPath = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            string targetDir = Path.Combine(appDataPath, @"Microsoft\Word\");
            Assembly assembly = Assembly.GetExecutingAssembly();
            string[] resources = assembly.GetManifestResourceNames();
            string location = targetDir + Environment.NewLine;

            foreach (string resource in resources)
            {
                location += resource + Environment.NewLine;
            }
            MessageBox.Show(location);
        }

        private void ExtractJsonFromResources()
        {
            string appDataPath = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            string targetDir = Path.Combine(appDataPath, @"Microsoft\Word\");

            Directory.CreateDirectory(targetDir);

            // Danh sách file JSON cần extract
            string[] jsonFiles = { "workflows.json", "config.json", "styles.json" };
            Assembly assembly = Assembly.GetExecutingAssembly();

            foreach (string fileName in jsonFiles)
            {
                string resourceName = $"TextAutomation.{fileName}";
                string targetPath = Path.Combine(targetDir, fileName);

                // Chỉ ghi nếu file chưa tồn tại
                if (!File.Exists(targetPath))
                {
                    using (Stream stream = assembly.GetManifestResourceStream(resourceName))
                    {
                        if (stream != null)
                        {
                            using (StreamReader reader = new StreamReader(stream))
                            {
                                File.WriteAllText(targetPath, reader.ReadToEnd());
                            }
                        }
                        else
                        {
                            MessageBox.Show($"Không tìm thấy resource: {resourceName}");
                        }
                    }
                }
            }
        }



        #region VSTO generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        
        #endregion
    }
}
