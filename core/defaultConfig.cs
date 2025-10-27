using System.Collections.Generic;
using System.IO;
using TextAutomation.Properties;

namespace TextAutomation
{
    public static class ConfigHelper
    {
        public static string GetConfigPath(string fileName)
        {
            return Path.Combine(Settings.Default.configLocation, fileName);
        }
    }
    public class pageConfig
    {
        // unit is cm
        public string description { get; set; }
        public float marginLeft { get; set; }
        public float marginRight { get; set; }
        public float marginTop { get; set; }
        public float marginBottom { get; set; }
        public float header { get; set; }
        public float footer { get; set; }
        public string psize { get; set; }
        public Microsoft.Office.Interop.Word.WdPaperSize paperSize { get; set; } = Microsoft.Office.Interop.Word.WdPaperSize.wdPaperA4;
        public float pageWidth { get; set; } = 21f;
        public float pageHeight { get; set; } = 29.7f;
    }
    public class fontConfig
    {
        public string Description { get; set; }
        public string name { get; set; }
        public float size { get; set; }
        public float spaceBefore { get; set; }
        public float spaceAfter { get; set; }
        public float lineSpacing { get; set; }
    }
    public class tabDotRightConfig
    {
        public string tabAlign { get; set; }
        public string tabType { get; set; }
        public bool tabClear { get; set; }
        public Microsoft.Office.Interop.Word.WdAlignmentTabAlignment GetTabAlignment(string tabAligns = null)
        {
            string tabAlign = tabAligns ?? this.tabAlign; // Use null-coalescing operator to handle default value
            switch (tabAlign)
            {
                case "chkTabAlignLeft":
                    return Microsoft.Office.Interop.Word.WdAlignmentTabAlignment.wdLeft;
                case "chkTabAlignCenter":
                    return Microsoft.Office.Interop.Word.WdAlignmentTabAlignment.wdCenter;
                case "chkTabAlignRight":
                    return Microsoft.Office.Interop.Word.WdAlignmentTabAlignment.wdRight;
                default:
                    return Microsoft.Office.Interop.Word.WdAlignmentTabAlignment.wdRight;
            }
        }
        public Microsoft.Office.Interop.Word.WdTabLeader GetTabLeader(string tabTypes=null)
        {
            string tabType = tabTypes ?? this.tabType;
            switch (tabType)
            {
                case "chkTabTypeDash":
                    return Microsoft.Office.Interop.Word.WdTabLeader.wdTabLeaderDashes;
                case "chkTabTypeLine":
                    return Microsoft.Office.Interop.Word.WdTabLeader.wdTabLeaderLines;
                case "chkTabTypeDottedNone":
                    return Microsoft.Office.Interop.Word.WdTabLeader.wdTabLeaderSpaces;
                default:
                    return Microsoft.Office.Interop.Word.WdTabLeader.wdTabLeaderDots;
            }
        }
    }
    public class defaultConfig
    {
        public List<fontConfig> font { get; set; } =new List<fontConfig>();
        public List<pageConfig> page { get; set; } = new List<pageConfig>();
        public tabDotRightConfig tabDotRight { get; set; } = new tabDotRightConfig();
        public void defaultConfigInit()
        {
            // Initialize default page configuration  
            page.Add(new pageConfig
            {
                description = "Default Page",
                marginLeft = 3,
                marginRight = 2,
                marginTop = 2,
                marginBottom = 2,
                header = 1.27f,
                footer = 1.27f,
                psize = "A4"
            });

            // Initialize default font configuration  
            font.Add(new fontConfig
            {
                Description = "Default Font",
                name = "Times New Roman",
                size = 13f,
                spaceBefore = 0f,
                spaceAfter = 0f,
                lineSpacing = 1.15f
            });

            // Initialize default tabDotRight configuration  
            tabDotRight.tabAlign = "chkTabAlignRight";
            tabDotRight.tabType = "chkTabTypeDotted";
            tabDotRight.tabClear = false;
        }
        public void defaultConfigSave(string path){
            string json = Newtonsoft.Json.JsonConvert.SerializeObject(this, Newtonsoft.Json.Formatting.Indented);
            File.WriteAllText(path, json);
        }
    }
}
