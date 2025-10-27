using Newtonsoft.Json.Converters;
using Newtonsoft.Json;
using System.Collections.Generic;
using System.Globalization;

namespace TextAutomation
{
    [JsonConverter(typeof(StringEnumConverter))]
    public enum msoBool
    {
        msoNone,
        msoTrue,
        msoFalse
    }
    public class Rules
    {
        public string name { get; set; }
        public string description { get; set; }
        public int priority { get; set; }
        public bool isEnabled { get; set; }
        //condition  
        public int indexPattern { get; set; }
        public string regexPattern { get; set; }
        public int isCaseSensitive { get; set; }
        //0: Skip, 1: Uppercase, 2: Lowercase, 3: Sentence
        public msoBool isBold { get; set; }
        public msoBool isItalic { get; set; }
        public int alignment { get; set; } = 0;

        //action  
        public string targetStyle { get; set; }
        public int level { get; set; }

        internal int CheckCondition(Microsoft.Office.Interop.Word.Range pr)
        {
            // Lấy text một lần
            string txt = pr.Text.Trim();
            if (string.IsNullOrEmpty(txt)) return 1;

            // Lấy font properties một lần
            var font = pr.Words[1].Font;
            //pr.ParagraphFormat.TabStops.Add(17, WdTabAlignment.wdAlignTabRight, WdTabLeader.wdTabLeaderDots);
            bool isPrBold = font.Bold == -1;
            bool isPrItalic = font.Italic == -1;

            // Check regex
            if (indexPattern != 0 && !string.IsNullOrEmpty(regexPattern))
            {
                if (!System.Text.RegularExpressions.Regex.IsMatch(txt, regexPattern))
                    return 2;
            }

            // Check case
            if (isCaseSensitive != 0)
            {
                if (isCaseSensitive == 1 && !txt.Equals(txt.ToUpper())) return 3;
                if (isCaseSensitive == 2 && !txt.Equals(txt.ToLower())) return 4;
                if (isCaseSensitive == 3 && !txt.Equals(CultureInfo.CurrentCulture.TextInfo.ToTitleCase(txt))) return 5;
            }

            // Check font
            if (isBold != msoBool.msoNone && ((isBold == msoBool.msoTrue) != isPrBold)) return 6;
            if (isItalic != msoBool.msoNone && ((isItalic == msoBool.msoTrue) != isPrItalic)) return 7;

            return 0;
        }
    }
    public class Workflow
    {
        public string flowName { get; set; }
        public string flowDescription { get; set; }
        public bool isSkipTable { get; set; }
        public bool isSkipInlineShape { get; set; }
        public bool isSkipLeveling { get; set; }
        public List<Rules> rules { get; set; }
    }
   public class Workflows
    {
        public List<Workflow> workflows { get; set; }
        //public List<UserStyle> UserStyles { get; set; }
    }

    
    public class WorkflowNode
    {
        public static Rules templateRules = new Rules
        {
            name = "DefaultRule",
            description = "This is a default rule template.",
            priority = 1,
            isEnabled = true,
            indexPattern = 0,
            regexPattern = string.Empty,
            isCaseSensitive = 0,
            isBold = msoBool.msoNone,
            isItalic = msoBool.msoNone,
            targetStyle = "Normal",
            level = 0
        };
        public static List<string> listPattern = new List<string>{"",
            @"^([IVXLCDM]+)[\.:–\-]?[ \t]+.+$",
            @"^([IVXLCDM]+\.\d+)[\.:\-]?[ \t]+.+$",
            @"^([IVXLCDM]+\.\d+\.\d+)[\.:\-]?[ \t]+.+$",
            @"^([IVXLCDM]+\.\d+\.\d+\.\d+)[\.:\-]?[ \t]+.+$",
            @"^([ivxlcdm]+)[\.:–\-]?[ \t]+.+$",
            @"^(\d+)[\.:–\-]?[ \t]+.+$",
            @"^(\d+\.\d+)[\.:–\-]?[ \t]+.+$",
            @"^(\d+\.\d+\.\d+)[\.:–\-]?[ \t]+.+$",
            @"^(\d+\.\d+\.\d+\.\d+)[\.:–\-]?[ \t]+.+$",
            @"^(Hình )\d+[\.:–\-]?[ \t]*.+$",
            @"^(Bảng )\d+[\.:–\-]?[ \t]*.+$",
            @"^(Sơ đồ )\d+[\.:–\-]?[ \t]*.+$"
        };
    }

}
