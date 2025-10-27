using Microsoft.Office.Tools.Ribbon;
using Microsoft.Office.Interop.Word;
using System;
using System.Linq;
using System.Text;
using System.Windows;
using System.Collections.Generic;
using System.Windows.Forms;
using MessageBox = System.Windows.MessageBox;
using System.IO;
using System.Text.RegularExpressions;
using System.Diagnostics;
using Newtonsoft.Json;
using System.Collections.Concurrent;
using System.Threading.Tasks;
//using System.Windows.Documents;

namespace TextAutomation
{
    public partial class Ribbon1
    {
        //myword = Globals.ThisAddIn.Application;
        public Workflows workflowList;
        public string workflowPath = ConfigHelper.GetConfigPath("workflows.json");
        public string documentPath = ConfigHelper.GetConfigPath("config.json");
        public string stylePath = ConfigHelper.GetConfigPath("styles.json");
        public string logPath = ConfigHelper.GetConfigPath("log.txt");
        private static readonly Regex _specialCharRegex = new Regex(
            @"^[\s\p{P}\p{S}]+$",
            RegexOptions.Compiled // Tối ưu tốc độ khi gọi nhiều lần
        );
        private OptimizedSpellChecker _spellChecker;
        private string _baseDictPath;
        public string originalWorkflowListJson;
        public defaultConfig _defaultConfig;
        public Microsoft.Office.Interop.Word.Application oWord;
        public Document doc;
        private void Ribbon1_Load(object sender, RibbonUIEventArgs e)
        {
            LoadDefaultConfig();
            LoadWorkflows();
            LoadTabTypeStatus();
            _baseDictPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                                       "Microsoft", "Word");
            _spellChecker = new OptimizedSpellChecker(_baseDictPath);
            //oWord.Documents.Open(@"F:\users\desktops\What is Lorem Ipsum.docx");

        }
        private void Ribbon1_Close(object sender, EventArgs e)
        {
            _defaultConfig.defaultConfigSave(documentPath);
        }
        private void Ribbon1_unload(object sender, RibbonUIEventArgs e)
        {
            
        }
        private void BindGalleryToWorkflows()
        {
            if (workflowList?.workflows == null || !workflowList.workflows.Any())
                return;

            galleryWorkflows.Items.Clear(); // Clear existing items in the gallery  

            foreach (var workflow in workflowList.workflows)
            {
                RibbonDropDownItem item = Globals.Factory.GetRibbonFactory().CreateRibbonDropDownItem();
                item.Label = workflow.flowName;
                item.OfficeImageId = "ChartFormatSelection";
                item.ScreenTip = workflow.flowDescription;
                //item.Image = global::TextAutomation.Properties.Resources._6b8bfee5848ac458e7a4e5281daaef03;
                galleryWorkflows.Items.Add(item);
            }

            if(_defaultConfig != null && _defaultConfig.font != null && _defaultConfig.page != null)
            {
                galleryFont.Items.Clear();
                foreach (var font in _defaultConfig.font)
                {
                    RibbonDropDownItem item = Globals.Factory.GetRibbonFactory().CreateRibbonDropDownItem();
                    item.Label = font.Description;
                    item.OfficeImageId = "GroupStyles";
                    galleryFont.Items.Add(item);
                }

                galleryPage.Items.Clear();
                foreach (var page in _defaultConfig.page)
                {
                    RibbonDropDownItem item = Globals.Factory.GetRibbonFactory().CreateRibbonDropDownItem();
                    item.Label = page.description;
                    item.OfficeImageId = "PageMarginsGallery";
                    galleryPage.Items.Add(item);
                }

                btnPageNumberCover.Items.Clear();
                for (var page = 1; page < 10; page++)
                {
                    RibbonDropDownItem item = Globals.Factory.GetRibbonFactory().CreateRibbonDropDownItem();
                    item.Label = $"Page {page}";
                    item.OfficeImageId = "PageMarginsGallery";
                    string iconPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                                           "Microsoft", "Word", "icon", "page_1.png");
                    if (File.Exists(iconPath))
                    {
                        item.Image = System.Drawing.Image.FromFile(iconPath);
                    }
                    btnPageNumberCover.Items.Add(item);
                }
            }
        }

        private void LoadWorkflows()
        {
            oWord = Globals.ThisAddIn.Application;
            if (oWord.Documents.Count > 0)
            { 
                doc = oWord.ActiveDocument;
            }

            try
            {
                originalWorkflowListJson = System.IO.File.ReadAllText(workflowPath);
                workflowList = Newtonsoft.Json.JsonConvert.DeserializeObject<Workflows>(originalWorkflowListJson);
                if (workflowList == null) return;

                //BindComboBoxToWorkflows();
                BindGalleryToWorkflows(); // Bind workflows to the gallery  
            }
            catch (System.Exception ex)
            {
                System.Windows.MessageBox.Show($"Error loading workflows: {ex.Message}", "Error");
            }
        }
        public float TabRoundPt(float pt) =>
            (float)Math.Round(pt * 0.2834645669f * 4) / (0.2834645669f * 4);

        public static bool IsNeedStrip(string str)
        {
            if (string.IsNullOrEmpty(str))
            {
                return false; // Empty string doesn't need stripping
            }

            // Check if the first character is a space or tab
            if (char.IsWhiteSpace(str[0]) || char.IsWhiteSpace(str[str.Length - 1]))
            {
                return true;
            }

            return false;
        }
        public float cm2pt(float centimeters)
        {
            return oWord.CentimetersToPoints(centimeters);
        }
        private void btnPageA4_Click(object sender, RibbonControlEventArgs e)
        {
            quickFormat_page(0);
        }

        private void btnRemoveShadow_Click(object sender, RibbonControlEventArgs e)
        {
            oWord.UndoRecord.StartCustomRecord("Clear Shadow");
            Document mydoc = oWord.ActiveDocument;
            Shading prShading = mydoc.Range().ParagraphFormat.Shading;
            prShading.Texture = WdTextureIndex.wdTextureNone;
            prShading.ForegroundPatternColor = WdColor.wdColorAutomatic;
            prShading.BackgroundPatternColor = WdColor.wdColorAutomatic;

            Shading fontShading = mydoc.Range().Font.Shading;
            fontShading.Texture = WdTextureIndex.wdTextureNone;
            fontShading.ForegroundPatternColor = WdColor.wdColorAutomatic;
            fontShading.BackgroundPatternColor = WdColor.wdColorAutomatic;
            oWord.UndoRecord.EndCustomRecord();
        }
        public void ApplyConfig<T>(Action<T> setter, Func<T> getter)
        {
            T value = getter();
            bool shouldApply = false;

            // Kiểm tra điều kiện theo kiểu dữ liệu
            if (typeof(T) == typeof(string))
            {
                shouldApply = !string.IsNullOrEmpty(value as string);
            }
            //else if (value is IComparable comparable)
            //{
            //    // Kiểm tra số >= 0 hoặc kiểu khác default
            //    shouldApply = comparable.CompareTo(0) >= 0 || comparable.CompareTo(default(T)) != 0;
            //}
            else if (value is IComparable comparable)
            {
                if (typeof(T) == typeof(float))
                    shouldApply = ((float)(object)value).CompareTo(0f) >= 0 || ((float)(object)value).CompareTo(default(float)) != 0;
                else
                    shouldApply = comparable.CompareTo(default(T)) != 0;
            }
            else if (value != null)
            {
                shouldApply = true; // Áp dụng nếu không null
            }

            if (shouldApply)
            {
                setter(value);
            }
        }

        private void btnQuickFormat_Click(object sender, RibbonControlEventArgs e)
        {
            quickFormat_font(0);
        }

        private void btnListToText_Click(object sender, RibbonControlEventArgs e)
        {
            Document mydoc = oWord.ActiveDocument;
            ListGallery outlineGallery = oWord.ListGalleries[WdListGalleryType.wdOutlineNumberGallery];
            foreach (ListLevel lev in outlineGallery.ListTemplates[6].ListLevels)
            {
                lev.TrailingCharacter = WdTrailingCharacter.wdTrailingSpace;
            }
            mydoc.Range().ListFormat.ConvertNumbersToText(Type.Missing);
        }

        private void btnCleanHeading_Click(object sender, RibbonControlEventArgs e)
        {
            Document mydoc = oWord.ActiveDocument;
            oWord.UndoRecord.StartCustomRecord("Style Heading to normal");
            oWord.ScreenUpdating = false;
            foreach (Paragraph pr in mydoc.Range().Paragraphs)
            {
                Microsoft.Office.Interop.Word.Style oldStyle = (Microsoft.Office.Interop.Word.Style)pr.Format.get_Style();
                if (oldStyle != null && oldStyle.NameLocal.StartsWith("Heading"))
                {
                    Font oldFont = pr.Range.Font.Duplicate;
                    ParagraphFormat oldPara = pr.Range.ParagraphFormat.Duplicate;
                    pr.set_Style(WdBuiltinStyle.wdStyleNormal);
                    pr.Range.Font = oldFont;
                    ParagraphFormat newPara = pr.Range.ParagraphFormat;
                    newPara.LeftIndent = oldPara.LeftIndent;
                    newPara.RightIndent = oldPara.RightIndent;
                    newPara.SpaceBefore = oldPara.SpaceBefore;
                    newPara.SpaceBeforeAuto = oldPara.SpaceBeforeAuto;
                    newPara.SpaceAfter = oldPara.SpaceAfter;
                    newPara.SpaceAfterAuto = oldPara.SpaceAfterAuto;
                    newPara.LineSpacingRule = oldPara.LineSpacingRule;
                    newPara.LineSpacing = oldPara.LineSpacing;
                    newPara.Alignment = oldPara.Alignment;
                    newPara.FirstLineIndent = oldPara.FirstLineIndent;
                    newPara.OutlineLevel = oldPara.OutlineLevel;
                    newPara.TabStops = oldPara.TabStops;
                }
            }
            oWord.ScreenUpdating = true;
            oWord.UndoRecord.EndCustomRecord();
        }

        private void btnClearHighlight_Click(object sender, RibbonControlEventArgs e)
        {
            Document mydoc = oWord.ActiveDocument;
            mydoc.Range().HighlightColorIndex = WdColorIndex.wdNoHighlight;
        }

        private void btnClearLevel_Click(object sender, RibbonControlEventArgs e)
        {
            Document mydoc = oWord.ActiveDocument;
            mydoc.Range().ParagraphFormat.OutlineLevel = WdOutlineLevel.wdOutlineLevelBodyText;
        }

        private void btnLeft2Justify_Click(object sender, RibbonControlEventArgs e)
        {
            Document mydoc = oWord.ActiveDocument;
            oWord.UndoRecord.StartCustomRecord("Left to justify");
            oWord.ScreenUpdating = false;
            foreach (Paragraph para in mydoc.Paragraphs)
            {
                if (para.Range.Words.Count > 12 && para.Format.Alignment == WdParagraphAlignment.wdAlignParagraphLeft)
                {
                    para.Alignment = WdParagraphAlignment.wdAlignParagraphJustify;
                }
            }
            oWord.ScreenUpdating = true;
            oWord.UndoRecord.EndCustomRecord();
        }

        //private void btnTabDotRight_Click(object sender, RibbonControlEventArgs e)
        //{
        //    RibbonButton clickedButton = sender as RibbonButton;
        //    if (clickedButton == null) return; // Kiểm tra null để tránh lỗi

        //    int tabCheck;
        //    switch (clickedButton.Name)
        //    {
        //        case "button1":
        //            tabCheck = 1;
        //            break;
        //        case "button3":
        //            tabCheck = 2;
        //            break;
        //        case "button4":
        //            tabCheck = 3;
        //            break;
        //        case "btnDot2tab":
        //            Dot2Tab();
        //            return;
        //        default:
        //            tabCheck = 0;
        //            break;
        //    }

        //    // Xử lý logic thay đổi ShowImage
        //    if (tabCheck == 0)
        //    {
        //        btnTabDelOld.ShowImage = !btnTabDelOld.ShowImage; // Đảo ngược trạng thái
        //        btnTabDelOld.Image = (btnTabDelOld.ShowImage) ? Properties.Resources.icon_checked_c8551108 : null;
        //    }
        //    else
        //    {
        //        btnTabLeft.ShowImage = (tabCheck == 1);
        //        btnTabCenter.ShowImage = (tabCheck == 2);
        //        btnTabRight.ShowImage = (tabCheck == 3);
        //        btnTabLeft.Image = (tabCheck == 1) ? Properties.Resources.icon_checked_c8551108 : null;
        //        btnTabCenter.Image = (tabCheck == 2) ? Properties.Resources.icon_checked_c8551108 : null;
        //        btnTabRight.Image = (tabCheck == 3) ? Properties.Resources.icon_checked_c8551108 : null;
        //    }
        //}
        public void Dot2Tab()
        {
            Document doc = oWord.ActiveDocument;
            Range searchRange;

            // Check if selection is an insertion point
            if (oWord.Selection.Type == WdSelectionType.wdSelectionIP)
            {
                searchRange = doc.Content;
            }
            else
            {
                searchRange = oWord.Selection.Range;
            }

            // Clear existing formatting
            searchRange.Find.ClearFormatting();
            searchRange.Find.Replacement.ClearFormatting();

            // Clear existing tab stops and add new right-aligned tab with dot leader
            float contentWidth = doc.PageSetup.TextColumns.Width;
            searchRange.Find.Replacement.ParagraphFormat.TabStops.ClearAll();
            searchRange.Find.Replacement.ParagraphFormat.TabStops.Add(contentWidth, WdTabAlignment.wdAlignTabRight, WdTabLeader.wdTabLeaderDots);

            // Configure find and replace
            searchRange.Find.Text = "[ ….^t]{4,}";
            searchRange.Find.Replacement.Text = "^t";
            searchRange.Find.Forward = true;
            searchRange.Find.Wrap = WdFindWrap.wdFindStop;
            searchRange.Find.Format = true;
            searchRange.Find.MatchCase = false;
            searchRange.Find.MatchWholeWord = false;
            searchRange.Find.MatchWildcards = true;
            searchRange.Find.MatchSoundsLike = false;
            searchRange.Find.MatchAllWordForms = false;

            // Execute replace all
            searchRange.Find.Execute(Replace: WdReplace.wdReplaceAll);
        }
        private void btnCloseAll_Click(object sender, RibbonControlEventArgs e)
        {
            foreach (Document doc in oWord.Documents)
            {
                if (doc.Saved == false)
                {
                    if (doc.Path == null)
                    {
                        string myDocumentsPath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                        string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                        string filePath = myDocumentsPath + "_" + timestamp + ".docx";
                        doc.SaveAs2(filePath, WdSaveFormat.wdFormatDocument);
                    }
                    else
                    {
                        doc.Save();
                    }
                }
                doc.Close();
            }
        }

        private void btnHeadingContent_Click(object sender, RibbonControlEventArgs e)
        {
            //var myform = new Form1();
            //myform.Show();
            //var myform = new flowUI();
            //myform.Show();
        }
        private void btnCleanFirstIndent_Click(object sender, RibbonControlEventArgs e)
        {
            //WdParagraphAlignment[] alignments = { WdParagraphAlignment.wdAlignParagraphLeft, 
            //    WdParagraphAlignment.wdAlignParagraphJustify,
            //    WdParagraphAlignment.wdAlignParagraphJustifyHi,
            //    WdParagraphAlignment.wdAlignParagraphDistribute};
            //Paragraphs prs;
            //WdParagraphAlignment oldAlignment;
            //if (oWord.Selection.Range.Characters.Count > 2)
            //{
            //    prs = oWord.Selection.Range.Paragraphs;
            //}
            //else {
            //    prs = oWord.ActiveDocument.Paragraphs;
            //}
            //foreach (Paragraph pr in prs)
            //{
            //    if (IsNeedStrip(pr.Range.Text))
            //    {
            //        oldAlignment = pr.Alignment;
            //        if (chkCSI_location.Checked) // Set First indent to None space character location (ONLY: left & Justify alignment)
            //        {
            //            if (!string.IsNullOrWhiteSpace(pr.Range.Text) && alignments.Contains(pr.Alignment))
            //            {
            //                foreach (Range wdChar in pr.Range.Characters)
            //                {
            //                    if (wdChar.Text!=" " && wdChar.Text!="\t")
            //                    {
            //                        pr.LeftIndent = TabRoundPt((float)wdChar.Information[WdInformation.wdHorizontalPositionRelativeToTextBoundary]);
            //                        break;
            //                    }
            //                }
            //            }
            //        }
            //        if (oldAlignment == WdParagraphAlignment.wdAlignParagraphCenter) {
            //            pr.Alignment = WdParagraphAlignment.wdAlignParagraphLeft;
            //        }
            //        pr.Range.Font.ColorIndex = WdColorIndex.wdDarkRed;
            //        pr.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
            //        pr.Alignment = oldAlignment;
            //    }
            //}
        }

        private void groupDocument_DialogLauncherClick(object sender, RibbonControlEventArgs e)
        {
            var dlg = new appConfigUI(_defaultConfig);
            //dlg.DefaultConfig = _defaultConfig;
            if (dlg.ShowDialog() == true)
            {
                string defaultConfigJson = Newtonsoft.Json.JsonConvert.SerializeObject(_defaultConfig);
                System.IO.File.WriteAllText(documentPath, defaultConfigJson);
                BindGalleryToWorkflows();
                MessageBox.Show("Configuration saved.");
            }
            else
            {
                MessageBox.Show("Configuration not saved.");
                LoadDefaultConfig();
            }
        }

        //private void tabsType_Click(object sender, RibbonControlEventArgs e)
        //{
        //    Document mydoc = oWord.ActiveDocument;
        //    float pgWidth = mydoc.PageSetup.TextColumns.Width;
        //    //PageSetup pg = oWord.Selection.Sections.PageSetup;
        //    WdAlignmentTabAlignment tabAlign = WdAlignmentTabAlignment.wdRight;
        //    WdTabLeader tabStyle;

        //    if (btnTabLeft.ShowImage == true)
        //    {
        //        tabAlign = WdAlignmentTabAlignment.wdLeft;
        //    }
        //    if (btnTabRight.ShowImage == true)
        //    {
        //        tabAlign = WdAlignmentTabAlignment.wdCenter;
        //    }
        //    if (btnTabCenter.ShowImage == true)
        //    {
        //        tabAlign = WdAlignmentTabAlignment.wdRight;
        //    }

        //    if (btnTabDelOld.ShowImage == true)
        //    {
        //        oWord.Selection.ParagraphFormat.TabStops.ClearAll();
        //    }
        //    switch (tabsType.SelectedItem.ToString())
        //    {
        //        case "Dash":
        //            tabStyle = WdTabLeader.wdTabLeaderDashes;
        //            break;
        //        case "Line":
        //            tabStyle = WdTabLeader.wdTabLeaderLines;
        //            break;
        //        case "Heavy":
        //            tabStyle = WdTabLeader.wdTabLeaderHeavy;
        //            break;
        //        case "None":
        //            tabStyle = WdTabLeader.wdTabLeaderSpaces;
        //            break;
        //        default:
        //            tabStyle = WdTabLeader.wdTabLeaderDots;
        //            break;
        //    }
        //    oWord.Selection.ParagraphFormat.TabStops.Add(pgWidth, tabAlign, tabStyle);
        //}

        private void btnClearSession_Click(object sender, RibbonControlEventArgs e)
        {
            Document doc = oWord.ActiveDocument;
            foreach (Section sec in doc.Sections)
            {
                Range firstParagraphRange = sec.Range.Paragraphs[1].Range;
                if ((bool)firstParagraphRange.get_Information(WdInformation.wdWithInTable))
                {
                    Table tbl = firstParagraphRange.Tables[1];
                    tbl.Range.Next().InsertParagraphBefore();
                    tbl.Range.Relocate((int)WdRelocate.wdRelocateDown);
                }
            }

            Find find = doc.Content.Find;
            find.Text = "^b"; // Ký hiệu ngắt Section
            find.Replacement.Text = "^m"; // Ký hiệu ngắt trang thủ công
            find.Forward = true;
            find.Wrap = WdFindWrap.wdFindContinue;
            find.Execute(Replace: WdReplace.wdReplaceAll);

        }

        private void btnManagement_Click(object sender, RibbonControlEventArgs e)
        {
            // Create an instance of the MainWindow form
            var mainWindow = new TextAutomation.autoLevels();

            // Show the form as a non-modal window
            //mainWindow.Show();

            // If you want the form to be modal, use ShowDialog instead:
            if (workflowList?.workflows == null || !workflowList.workflows.Any())
                return;

            int curentIndex = galleryWorkflows.SelectedItemIndex;
            mainWindow.ShowDialog();
            BindGalleryToWorkflows();
        }
        private void btnWF_AddReference_Click(object sender, RibbonControlEventArgs e)
        {
            Document doc = oWord.ActiveDocument;
        }
        private void btnAddStyle_Click(object sender, RibbonControlEventArgs e)
        {
            //Microsoft.Office.Interop.Word.Application oWord = Globals.ThisAddIn.Application;
            Document activeDoc = oWord.ActiveDocument;
            // Trong code gọi ApplyStylesWindow
            if (activeDoc == null)
            {
                MessageBox.Show("No active Word document found.", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            try
            {
                // Gọi phương thức tĩnh để load dữ liệu styles
                List<userStyle> stylesToOffer = StyleIOManager.LoadStyles(stylePath);
                if (!stylesToOffer.Any())
                {
                    MessageBox.Show("No custom styles found in the configuration file.", "Information", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                // Tạo và hiển thị cửa sổ ApplyStylesWindow
                autoStylesUI applyWindow = new autoStylesUI(stylesToOffer, activeDoc);
                applyWindow.ShowDialog(); // Hoặc Show()
            }
            catch (Exception ex)
            {
                // Xử lý lỗi nếu StyleIOManager.LoadStyles ném lỗi (ví dụ: không có quyền đọc file)
                MessageBox.Show($"An error occurred while preparing styles: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void btnStyleConfig_Click(object sender, RibbonControlEventArgs e)
        {
            autoStyles dlg = new autoStyles();
            dlg.ShowDialog();
        }
        private void btnStyleAdd_Click(object sender, RibbonControlEventArgs e)
        {
            Paragraph para=null;
            try
            {
                para = oWord.Selection.Range.Paragraphs[1];
                autoStyles dlg = new autoStyles(para);
                dlg.Show();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void galleryWorkflows_Click(object sender, RibbonControlEventArgs e)
        {
            // Khởi tạo Word application
            Document doc = oWord.ActiveDocument;
            if (doc == null) return;

            // Cấu hình ban đầu
            oWord.Visible = true;
            oWord.Activate();
            oWord.ScreenUpdating = false;
            oWord.DisplayAlerts = WdAlertLevel.wdAlertsNone;
            doc.TrackRevisions = false;
            doc.SpellingChecked = false;
            doc.GrammarChecked = false;

            // Bắt đầu undo record
            UndoRecord undoRecord = oWord.UndoRecord;
            undoRecord.StartCustomRecord("Muc lục tự động");
            var logContent = new StringBuilder();
            try
            {

                var currentWorkflow = workflowList.workflows.FirstOrDefault(w => w.flowName == galleryWorkflows.SelectedItem.Label);

                //var rules = currentWorkflow.rules.Where(r => r.isEnabled).OrderBy(r => r.priority).ToList();
                var rules = currentWorkflow.rules.Where(r => r.isEnabled).ToList();

                // Lấy tất cả paragraphs một lần
                var paragraphs = doc.Paragraphs.Cast<Paragraph>().ToList();

                System.Threading.Tasks.Parallel.ForEach(paragraphs, paragraph =>
                {
                    // Kiểm tra điều kiện bỏ qua
                    if (currentWorkflow.isSkipTable && (bool)paragraph.Range.Information[WdInformation.wdWithInTable])
                        return;

                    if (currentWorkflow.isSkipInlineShape && paragraph.Range.InlineShapes.Count > 0)
                        return;

                    if (currentWorkflow.isSkipLeveling && (int)paragraph.OutlineLevel > 0 && (int)paragraph.OutlineLevel <= 9)
                        return;

                    if (string.IsNullOrWhiteSpace(paragraph.Range.Text))
                        return;

                    // Lưu trữ text một lần để tránh truy cập COM nhiều lần
                    string paragraphText = paragraph.Range.Text.Trim();
                    Range paragraphRange = paragraph.Range;

                    // Kiểm tra từng rule
                    foreach (Rules rule in rules)
                    {
                        int check = rule.CheckCondition(paragraphRange);
                        logContent.AppendLine($"{check}->{rule.name} -> {paragraphText}");

                        if (check == 0)
                        {
                            // Áp dụng style nếu có
                            if (!string.IsNullOrEmpty(rule.targetStyle))
                            {
                                paragraphRange.set_Style(rule.targetStyle);
                            }

                            // Áp dụng level nếu có
                            if (rule.level > 0)
                            {
                                paragraph.OutlineLevel = (WdOutlineLevel)rule.level;
                            }
                            break;
                        }
                    }
                });
            }
            catch
            {
                System.Windows.MessageBox.Show("Error applying rules.", "Error");
            }
            finally
            {
                System.IO.File.AppendAllText(logPath, logContent.ToString(), System.Text.Encoding.UTF8);
                undoRecord.EndCustomRecord();
                oWord.DisplayAlerts = WdAlertLevel.wdAlertsAll;
                oWord.ScreenUpdating = true;
                System.Windows.MessageBox.Show("Rules applied successfully.", "Success");
            }
        }

        private void LoadDefaultConfig()
        {
            try
            {
                if (System.IO.File.Exists(documentPath))
                {
                    string defaultConfigJson = System.IO.File.ReadAllText(documentPath);
                    _defaultConfig = Newtonsoft.Json.JsonConvert.DeserializeObject<defaultConfig>(defaultConfigJson);
                    if (_defaultConfig == null)
                    {
                        System.Windows.MessageBox.Show("Default configuration is empty or invalid.", "Warning");
                    }
                }
                else
                {
                    _defaultConfig = new defaultConfig();
                    _defaultConfig.defaultConfigInit();

                    string defaultConfigJson = Newtonsoft.Json.JsonConvert.SerializeObject(_defaultConfig);
                    System.IO.File.WriteAllText(documentPath, defaultConfigJson);
                }
            }
            catch (System.Exception ex)
            {
                System.Windows.MessageBox.Show($"Error loading default configuration: {ex.Message}", "Error");
            }
        }

        private void btnTablesFittopage_Click(object sender, RibbonControlEventArgs e)
        {
            Document mydoc = oWord.ActiveDocument;
            foreach (Table table in mydoc.Tables)
            {
                table.AutoFitBehavior(WdAutoFitBehavior.wdAutoFitWindow);
            }
            MessageBox.Show("All tables have been adjusted to fit the page width.", "Success");
        }

        private void btnTablesFitContent_Click(object sender, RibbonControlEventArgs e)
        {
            Document mydoc = oWord.ActiveDocument;
            foreach (Table table in mydoc.Tables)
            {
                table.AutoFitBehavior(WdAutoFitBehavior.wdAutoFitContent);
                table.AutoFitBehavior(WdAutoFitBehavior.wdAutoFitWindow);
            }
            MessageBox.Show("All tables have been adjusted to fit their content.", "Success");
        }

        private void btnTablesConvertToTab_Click(object sender, RibbonControlEventArgs e)
        {
            Document mydoc = oWord.ActiveDocument;
            foreach (Table table in mydoc.Tables)
            {
                table.ConvertToText(WdTableFieldSeparator.wdSeparateByTabs);
            }
            MessageBox.Show("All tables have been converted to tab-separated text.", "Success");
        }

        private void btnTablesConvertToPara_Click(object sender, RibbonControlEventArgs e)
        {
            Document mydoc = oWord.ActiveDocument;
            foreach (Table table in mydoc.Tables)
            {
                table.ConvertToText(WdTableFieldSeparator.wdSeparateByParagraphs);
            }
            MessageBox.Show("All tables have been converted to paragraph-separated text.", "Success");
        }

        private void btnTableSetDefaultBorder_Click(object sender, RibbonControlEventArgs e)
        {
            Document mydoc = oWord.ActiveDocument;
            foreach (Table table in mydoc.Tables)
            {
                table.Borders.Enable = 1; // Enable all borders  
                foreach (Border border in table.Borders)
                {
                    border.LineStyle = WdLineStyle.wdLineStyleSingle;
                    border.LineWidth = WdLineWidth.wdLineWidth050pt;
                    border.Color = WdColor.wdColorAutomatic;
                }
            }
            MessageBox.Show("Default borders have been applied to all tables.", "Success");
        }
        private void btnTableSetDefaultTable_Click(object sender, RibbonControlEventArgs e)
        {
            Document mydoc = oWord.ActiveDocument;
            WdLineStyle lineStyle = WdLineStyle.wdLineStyleSingle;
            WdLineWidth lineWidth = WdLineWidth.wdLineWidth075pt;
            WdColor borderColor = WdColor.wdColorAutomatic;

            float pt0 = Globals.ThisAddIn.Application.CentimetersToPoints(0f);
            float pt015 = Globals.ThisAddIn.Application.CentimetersToPoints(0.19f);
            float pt06 = Globals.ThisAddIn.Application.CentimetersToPoints(0.6f);

            WdBorderType[] borderTypes = new[] {
               WdBorderType.wdBorderLeft,
               WdBorderType.wdBorderRight,
               WdBorderType.wdBorderTop,
               WdBorderType.wdBorderBottom,
               WdBorderType.wdBorderHorizontal,
               WdBorderType.wdBorderVertical
            };

            foreach (Table table in mydoc.Tables)
            {
                table.Borders.Enable = 1;

                foreach (WdBorderType borderType in borderTypes)
                {
                    var border = table.Borders[borderType];
                    border.LineStyle = lineStyle;
                    border.LineWidth = lineWidth;
                    border.Color = borderColor;
                }

                table.Borders.Shadow = false;

                table.TopPadding = pt0;
                table.BottomPadding = pt0;
                table.LeftPadding = pt015;
                table.RightPadding = pt015;
                table.Spacing = 0f;
                table.AllowPageBreaks = true;
                table.AllowAutoFit = true;

                var rows = table.Rows;
                rows.WrapAroundText = 0;
                rows.Alignment = WdRowAlignment.wdAlignRowLeft;
                rows.HeightRule = WdRowHeightRule.wdRowHeightAtLeast;
                rows.Height = pt06;
            }
        }

        private void btnFixOrphans_Click(object sender, RibbonControlEventArgs e)
        {
            var sw = Stopwatch.StartNew();
            Document doc = oWord.ActiveDocument;
            oWord.ScreenUpdating = false;
            oWord.DisplayAlerts = WdAlertLevel.wdAlertsNone;
            doc.TrackRevisions = false;
            doc.SpellingChecked = false;
            doc.GrammarChecked = false;
            int orphanCount = 0;
                oWord.UndoRecord.StartCustomRecord("Fix orphaned words");
            try
            {
                foreach (Paragraph paragraph in doc.Paragraphs.Cast<Paragraph>()
                                                  .Where(p => p.Range.ComputeStatistics(WdStatistic.wdStatisticLines) > 1))
                {
                    Range paragraphRange = paragraph.Range;
                    int lineCount = paragraphRange.ComputeStatistics(WdStatistic.wdStatisticLines);

                    if (lineCount <= 1) continue;

                    if (IsOrphan(paragraphRange))
                    {
                        if(FixOrphan(paragraphRange, lineCount)) orphanCount++;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show($"Error: {ex.Message}", "Error",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
            finally
            {
                oWord.UndoRecord.EndCustomRecord();
                oWord.DisplayAlerts = WdAlertLevel.wdAlertsAll;
                oWord.ScreenUpdating = true;
                oWord.ScreenRefresh();
                sw.Stop();
                MessageBox.Show($"Done in {sw.ElapsedMilliseconds} ms\n{orphanCount}/{doc.Paragraphs.Count} orphans fixed", "Time");
            }
        }

        private bool IsOrphan(Range paragraphRange)
        {
            int? lastValidLine = null;
            int? secondLastValidLine = null;

            // Duyệt từ cuối lên đầu
            for (int i = paragraphRange.Words.Count; i >= 1; i--)
            {
                Range word = paragraphRange.Words[i];
                if (!IsValidWord(word.Text)) continue;

                int currentLine = (int)word.Information[WdInformation.wdFirstCharacterLineNumber];

                // Lần đầu gặp từ hợp lệ (từ cuối cùng)
                if (!lastValidLine.HasValue)
                {
                    lastValidLine = currentLine;
                    continue;
                }

                // Lần thứ hai gặp từ hợp lệ (từ áp chót)
                if (!secondLastValidLine.HasValue)
                {
                    secondLastValidLine = currentLine;

                    // So sánh 2 dòng cuối
                    return secondLastValidLine != lastValidLine;
                }
            }

            return false; // Không đủ 2 từ hợp lệ
        }
        private bool IsValidWord(string wordText)
        {
            wordText = wordText.Trim();
            return !string.IsNullOrEmpty(wordText) &&
                   !IsSpecialCharacter(wordText) &&
                   wordText.Length > 1;
        }

        private bool FixOrphan(Range paragraphRange, int originalLineCount)
        {
            float originalSpacing = paragraphRange.Font.Spacing;
            float spacingStep = 0.1f;
            int maxAttempts = 5;

            for (int i = 0; i < maxAttempts; i++)
            {
                paragraphRange.Font.Spacing -= spacingStep;
                if (paragraphRange.ComputeStatistics(WdStatistic.wdStatisticLines) < originalLineCount)
                {
                    paragraphRange.Font.ColorIndex = WdColorIndex.wdRed;
                    return true;
                }
            }

            paragraphRange.Font.Spacing = originalSpacing;
            return false;
        }

        private bool IsSpecialCharacter(string text)
        {
            return string.IsNullOrEmpty(text) || _specialCharRegex.IsMatch(text);
        }
        public void quickFormat_font(int index)
        {
            if (index < 0 || index >= _defaultConfig.font.Count)
                index=0;

            Document mydoc = oWord.ActiveDocument;
            oWord.UndoRecord.StartCustomRecord($"Auto format font:{_defaultConfig.font[index].Description}");
            mydoc.Range().LanguageID = WdLanguageID.wdEnglishUS;
            ApplyConfig((name) => mydoc.Range().Font.Name = name, () => _defaultConfig.font[index].name);
            ApplyConfig((size) => mydoc.Range().Font.Size = size, () => _defaultConfig.font[index].size);

            ParagraphFormat docPara = mydoc.Range().ParagraphFormat;
            ApplyConfig((spaceBefore) => docPara.SpaceBefore = spaceBefore, () => _defaultConfig.font[index].spaceBefore);
            ApplyConfig((spaceAfter) => docPara.SpaceAfter = spaceAfter, () => _defaultConfig.font[index].spaceAfter);
            docPara.SpaceBeforeAuto = 0;
            docPara.SpaceAfterAuto = 0;
            if (_defaultConfig.font[index].lineSpacing == 1)
            {
                docPara.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
            }
            else if (_defaultConfig.font[index].lineSpacing == 1.5)
            {
                docPara.LineSpacingRule = WdLineSpacing.wdLineSpace1pt5;
            }
            else if (_defaultConfig.font[index].lineSpacing == 2)
            {
                docPara.LineSpacingRule = WdLineSpacing.wdLineSpaceDouble;
            }
            else
            {
                docPara.LineSpacingRule = WdLineSpacing.wdLineSpaceMultiple;
                ApplyConfig((lineSpacing) => docPara.LineSpacing = lineSpacing, () => _defaultConfig.font[index].lineSpacing);
            }
            oWord.UndoRecord.EndCustomRecord();
        }
        public void quickFormat_page(int index)
        {
            if (index < 0 || index >= _defaultConfig.page.Count)
                index = 0;
            pageConfig currentConfig = _defaultConfig.page[index];
            Document mydoc = oWord.ActiveDocument;
            oWord.UndoRecord.StartCustomRecord($"Auto format page:{currentConfig.description}");

            foreach (Section section in mydoc.Sections)
            {
                if (currentConfig.paperSize == WdPaperSize.wdPaperCustom)
                 {
                        if (currentConfig.pageWidth > 0 && currentConfig.pageHeight > 0)
                        {
                            section.PageSetup.PageWidth = cm2pt(currentConfig.pageWidth);
                            section.PageSetup.PageHeight = cm2pt(currentConfig.pageHeight);
                        }
                    }
                    else
                    {
                        section.PageSetup.PaperSize = currentConfig.paperSize;
                }
                if (chkAutoMargin.Checked==true && section.PageSetup.Orientation==WdOrientation.wdOrientLandscape) {
                    section.PageSetup.LeftMargin = cm2pt(currentConfig.marginBottom);
                    section.PageSetup.RightMargin = cm2pt(currentConfig.marginTop);
                    section.PageSetup.TopMargin = cm2pt(currentConfig.marginLeft);
                    section.PageSetup.BottomMargin = cm2pt(currentConfig.marginRight);
                    
                }
                else
                {
                    section.PageSetup.LeftMargin = cm2pt(currentConfig.marginLeft);
                    section.PageSetup.RightMargin = cm2pt(currentConfig.marginRight);
                    section.PageSetup.TopMargin = cm2pt(currentConfig.marginTop);
                    section.PageSetup.BottomMargin = cm2pt(currentConfig.marginBottom);
                }
                section.PageSetup.HeaderDistance = cm2pt(currentConfig.header);
                section.PageSetup.FooterDistance = cm2pt(currentConfig.footer);
                //section.PageSetup.PaperSize = WdPaperSize.wdPaperA4;
            }
            oWord.UndoRecord.EndCustomRecord();
        }
        private void galleryFont_Click(object sender, RibbonControlEventArgs e)
        {
            //MessageBox.Show($"Just click item: {_defaultConfig.font[galleryFont.SelectedItemIndex].Description}");
            quickFormat_font(galleryFont.SelectedItemIndex);
        }

        private void galleryPage_Click(object sender, RibbonControlEventArgs e)
        {
            //MessageBox.Show($"Just click item: {_defaultConfig.page[galleryPage.SelectedItemIndex].description}");
            quickFormat_page(galleryPage.SelectedItemIndex);
        }

        private void splitButton1_Click(object sender, RibbonControlEventArgs e)
        {
            quickFormat_font(0);
        }

        private void galleryStyles_Click(object sender, RibbonControlEventArgs e)
        {
            MessageBox.Show("bla bla");
        }

        private void btn_SpellAll_Click(object sender, RibbonControlEventArgs e)
        {

        }
        ////////////// -- Spell Check -- ////////////////////
        private async void btnSpellDocument_Click(object sender, RibbonControlEventArgs e)
        {
            if (oWord.Selection.Type == WdSelectionType.wdSelectionIP)
            {
                await CheckSpellingAsync(Globals.ThisAddIn.Application.ActiveDocument.Range(), "toàn bộ tài liệu");
            }
            else
            {
                await CheckSpellingAsync(oWord.Selection.Range, "vùng chọn");
            }
        }

        private async System.Threading.Tasks.Task CheckSpellingAsync(Range range, string scope)
        {
            var progress = new Progress<SpellCheckProgress>();
            var progressForm = new ProgressForm();

            try
            {
                progressForm.Show();
                var settings = GetCurrentSettings();
                var result = await _spellChecker.CheckSpellingAsync(range, settings, progress);

                System.Windows.MessageBox.Show($"Đã kiểm tra xong {scope}\n" +
                                  $"Thời gian: {result.ElapsedTime.TotalSeconds:F1} giây\n" +
                                  $"Từ sai: {result.ErrorCount}/{result.TotalWords}\n" +
                                  $"Tốc độ: {result.WordsPerSecond:F0} từ/giây",
                                  "Kết quả kiểm tra", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show($"Lỗi: {ex.Message}", "Lỗi", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Error);
            }
            finally
            {
                progressForm?.Close();
            }
        }

        private SpellCheckSettings GetCurrentSettings()
        {
            return new SpellCheckSettings
            {
                CheckUnicode = chk_uni.Checked,
                CheckVNI = chk_vni.Checked,
                CheckCompound = chk_tohop.Checked,
                CheckUserDict = chk_UserDict.Checked,
                EnableCompoundWordDetection = true,
                EnableCommonErrorCorrection = true
            };
        }

        private void btnClearAll_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Application.ActiveDocument.Range().HighlightColorIndex = WdColorIndex.wdNoHighlight;

            // Corrected MessageBox usage  
            System.Windows.MessageBox.Show("Đã cập nhật từ điển thành công!", "Thông báo", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Information);
        }

        private void btnUpdateDictionary_Click(object sender, RibbonControlEventArgs e)
        {
            _spellChecker.ReloadDictionaries();
            MessageBox.Show("Đã cập nhật từ điển thành công!", "Thông báo",
                          System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Information);
        }

        private void chkTabType_Click(object sender, RibbonControlEventArgs e)
        {
            if (sender is RibbonCheckBox clickedCheckBox)
            {
                // Uncheck all checkboxes  
                chkTabTypeNone.Checked = false;
                chkTabTypeDash.Checked = false;
                chkTabTypeDotted.Checked = false;
                chkTabTypeLine.Checked = false;

                // Check the clicked checkbox  
                clickedCheckBox.Checked = true;

                // Save the status to the private variable  
                _defaultConfig.tabDotRight.tabType = clickedCheckBox.Name;
            }
        }

        // Add a method to load the tab type status when the application loads  
        private void LoadTabTypeStatus()
        {

            if (!string.IsNullOrEmpty(_defaultConfig.tabDotRight.tabType))
            {
                // Reset all checkboxes  
                chkTabTypeNone.Checked = false;
                chkTabTypeDash.Checked = false;
                chkTabTypeDotted.Checked = false;
                chkTabTypeLine.Checked = false;

                // Check the checkbox corresponding to the saved status  
                RibbonCheckBox checkBoxToLoad = this.GetType().GetField(_defaultConfig.tabDotRight.tabType,
                    System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)?.GetValue(this) as RibbonCheckBox;

                if (checkBoxToLoad != null)
                {
                    checkBoxToLoad.Checked = true;
                }
            }
            if (!string.IsNullOrEmpty(_defaultConfig.tabDotRight.tabAlign))
            {
                // Reset all checkboxes  
                chkTabAlignLeft.Checked = false;
                chkTabAlignCenter.Checked = false;
                chkTabAlignRight.Checked = false;

                // Check the checkbox corresponding to the saved status  
                RibbonCheckBox checkBoxToLoad = this.GetType().GetField(_defaultConfig.tabDotRight.tabAlign,
                    System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)?.GetValue(this) as RibbonCheckBox;

                if (checkBoxToLoad != null)
                {
                    checkBoxToLoad.Checked = true;
                }
            }
            if (_defaultConfig?.tabDotRight?.tabClear == true)
            {
                chkTabClearOld.Checked = true;
            }
            else
            {
                chkTabClearOld.Checked = false;
            }
        }

        
        private void chkTabAlign_Click(object sender, RibbonControlEventArgs e)
        {
            if (sender is RibbonCheckBox clickedCheckBox)
            {
                // Uncheck all checkboxes
                chkTabAlignLeft.Checked = false;
                chkTabAlignCenter.Checked = false;
                chkTabAlignRight.Checked = false;

                // Check the clicked checkbox
                clickedCheckBox.Checked = true;

                // Save the status to the private variable
                _defaultConfig.tabDotRight.tabAlign = clickedCheckBox.Name;
            }
        }

        private void btnTabDotRight_Click_1(object sender, RibbonControlEventArgs e)
        {
            Document mydoc = oWord.ActiveDocument;
            float pgWidth = mydoc.PageSetup.TextColumns.Width;
            WdTabLeader tabStyle = _defaultConfig.tabDotRight.GetTabLeader(_defaultConfig.tabDotRight.tabType);
            WdAlignmentTabAlignment tabAlign = _defaultConfig.tabDotRight.GetTabAlignment(_defaultConfig.tabDotRight.tabAlign);
            if (_defaultConfig.tabDotRight.tabClear == true)
            {
                oWord.Selection.ParagraphFormat.TabStops.ClearAll();
            }
            oWord.Selection.ParagraphFormat.TabStops.Add(pgWidth, tabAlign, tabStyle);
        }

        private void chkTabClearOld_Click(object sender, RibbonControlEventArgs e)
        {
            _defaultConfig.tabDotRight.tabClear = chkTabClearOld.Checked;
        }

        private void btnTabFix_Click(object sender, RibbonControlEventArgs e)
        {
            Document doc = oWord.ActiveDocument;
            Range searchRange;

            // Check if selection is an insertion point
            if (oWord.Selection.Type == WdSelectionType.wdSelectionIP)
            {
                searchRange = doc.Content;
            }
            else
            {
                searchRange = oWord.Selection.Range;
            }

            // Clear existing formatting
            searchRange.Find.ClearFormatting();
            searchRange.Find.Replacement.ClearFormatting();

            // Clear existing tab stops and add new right-aligned tab with dot leader
            float contentWidth = doc.PageSetup.TextColumns.Width;
            searchRange.Find.Replacement.ParagraphFormat.TabStops.ClearAll();
            searchRange.Find.Replacement.ParagraphFormat.TabStops.Add(contentWidth, _defaultConfig.tabDotRight.GetTabAlignment(), _defaultConfig.tabDotRight.GetTabLeader());

            // Configure find and replace
            searchRange.Find.Text = "[ ….^t]{4,}";
            searchRange.Find.Replacement.Text = "^t";
            searchRange.Find.Forward = true;
            searchRange.Find.Wrap = WdFindWrap.wdFindStop;
            searchRange.Find.Format = true;
            searchRange.Find.MatchCase = false;
            searchRange.Find.MatchWholeWord = false;
            searchRange.Find.MatchWildcards = true;
            searchRange.Find.MatchSoundsLike = false;
            searchRange.Find.MatchAllWordForms = false;

            // Execute replace all
            searchRange.Find.Execute(Replace: WdReplace.wdReplaceAll);
        }

        private void btnPageNumberInsert_Click(object sender, RibbonControlEventArgs e)
        {
            // Xác định loại header/footer và kiểu đánh số từ nút được nhấn
            string buttonId = ((RibbonControl)sender).Id;
            bool isFooter = buttonId.Contains("F"); // F = Footer, H = Header
            bool isRoman = buttonId.Contains("L"); // L = số thường (1,2,3), N = số La Mã (i,ii,iii)

            // Lấy section hiện tại
            Section sec = oWord.Selection.Sections[1];

            // Lấy header hoặc footer tương ứng
            HeaderFooter hf = isFooter ?
                sec.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary] :
                sec.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary];

            // Thiết lập cơ bản
            hf.LinkToPrevious = false;
            hf.Range.Delete();

            // Đặt khoảng cách (chỉ áp dụng cho footer)
            if (isFooter)
            {
                sec.PageSetup.FooterDistance = sec.PageSetup.BottomMargin - oWord.CentimetersToPoints((float)0.7);
            }
            else
            {
                sec.PageSetup.HeaderDistance = sec.PageSetup.TopMargin - oWord.CentimetersToPoints((float)0.7);
            }

            // Thiết lập range và căn giữa
            Range rng = hf.Range;
            rng.Collapse(WdCollapseDirection.wdCollapseStart);
            rng.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphCenter;

            // Thêm số trang
            Field fld = rng.Fields.Add(
                Range: rng,
                Type: WdFieldType.wdFieldPage,
                Text: null,
                PreserveFormatting: false);

            // Định dạng font
            fld.Result.Font.Name = "Times New Roman";
            fld.Result.Font.Size = 12;

            // Cấu hình kiểu đánh số trang
            PageNumbers pageNumbers = hf.PageNumbers;
            pageNumbers.RestartNumberingAtSection = true;
            pageNumbers.StartingNumber = 1;
            pageNumbers.NumberStyle = isRoman ?
                WdPageNumberStyle.wdPageNumberStyleLowercaseRoman :
                WdPageNumberStyle.wdPageNumberStyleArabic;
            pageNumbers.IncludeChapterNumber = false;

            // Thiết lập chế độ xem
            if (oWord.ActiveWindow.View.SplitSpecial != WdSpecialPane.wdPaneNone)
            {
                oWord.ActiveWindow.Panes[2].Close();
            }

            if (oWord.ActiveWindow.ActivePane.View.Type != WdViewType.wdPrintView)
            {
                oWord.ActiveWindow.ActivePane.View.Type = WdViewType.wdPrintView;
            }
        }

        private void btnPageNumberCover_Click(object sender, RibbonControlEventArgs e)
        {
            MessageBox.Show("Cover", btnPageNumberCover.SelectedItem.Label);
            bool applyToFirstPageOnly = btnPageNumberCoverFirst.Checked;
            bool originalScreenUpdating = oWord.ScreenUpdating;
            WdAlertLevel originalDisplayAlerts = oWord.DisplayAlerts;

            try
            {
                // Tắt các tính năng không cần thiết để tối ưu tốc độ
                oWord.ScreenUpdating = false;
                oWord.DisplayAlerts = WdAlertLevel.wdAlertsNone;

                // Lấy section đầu tiên trong vùng chọn
                Section section = oWord.Selection.Sections[1];
                Borders borders = section.Borders;

                // Thiết lập thuộc tính chung trước để giảm số lần gọi COM
                borders.DistanceFrom = WdBorderDistanceFrom.wdBorderDistanceFromText;
                borders.AlwaysInFront = false;
                borders.SurroundHeader = false;
                borders.SurroundFooter = false;
                borders.JoinBorders = false;
                borders.DistanceFromTop = 1;
                borders.DistanceFromLeft = 4;
                borders.DistanceFromBottom = 1;
                borders.DistanceFromRight = 4;
                borders.Shadow = false;
                borders.EnableFirstPageInSection = true;
                borders.EnableOtherPagesInSection = !applyToFirstPageOnly;

                // Tạo một mảng các border cần thiết lập
                WdBorderType[] borderTypes = new WdBorderType[] {
            WdBorderType.wdBorderLeft,
            WdBorderType.wdBorderRight,
            WdBorderType.wdBorderTop,
            WdBorderType.wdBorderBottom
        };

                // Thiết lập các border trong một vòng lặp
                foreach (WdBorderType borderType in borderTypes)
                {
                    Border border = borders[borderType];
                    border.LineStyle = (borderType == WdBorderType.wdBorderLeft || borderType == WdBorderType.wdBorderTop)
                        ? WdLineStyle.wdLineStyleThinThickSmallGap
                        : WdLineStyle.wdLineStyleThickThinSmallGap;
                    border.LineWidth = WdLineWidth.wdLineWidth300pt;
                    border.Color = WdColor.wdColorAutomatic;
                }

                // Thiết lập mặc định (chỉ cần làm 1 lần)
                oWord.Options.DefaultBorderLineStyle = WdLineStyle.wdLineStyleThinThickSmallGap;
                oWord.Options.DefaultBorderLineWidth = WdLineWidth.wdLineWidth300pt;
                oWord.Options.DefaultBorderColor = WdColor.wdColorAutomatic;
            }
            finally
            {
                // Khôi phục các thiết lập ban đầu
                oWord.ScreenUpdating = originalScreenUpdating;
                oWord.DisplayAlerts = originalDisplayAlerts;

                oWord.ScreenRefresh();
            }

        }

        private void galleryClear_Click(object sender, RibbonControlEventArgs e)
        {

        }
    }

    public class OptimizedSpellChecker
    {
        private readonly ConcurrentDictionary<DictionaryType, HashSet<string>> _dictionaries;
        private readonly ConcurrentDictionary<string, bool> _wordCache;
        private readonly Dictionary<string, string> _commonErrors;
        private readonly Dictionary<string, HashSet<string>> _compoundWords;
        private readonly string _basePath;

        // Compiled regex patterns for better performance
        private static readonly Regex SymbolRegex = new Regex(@"[0-9\\—\x07!@#$%^&*()_+\-=<>?,./""':;{}\[\]]",
                                                              RegexOptions.Compiled);
        private static readonly Regex VietnameseWordRegex = new Regex(@"^[a-zA-ZÀ-ỹ]+$",
                                                                     RegexOptions.Compiled);
        private static readonly Regex ApostropheRegex = new Regex(@"'", RegexOptions.Compiled);

        public OptimizedSpellChecker(string basePath)
        {
            _basePath = basePath;
            _dictionaries = new ConcurrentDictionary<DictionaryType, HashSet<string>>();
            _wordCache = new ConcurrentDictionary<string, bool>();
            _commonErrors = new Dictionary<string, string>();
            _compoundWords = new Dictionary<string, HashSet<string>>();

            InitializeAsync();
        }

        private async void InitializeAsync()
        {
            await System.Threading.Tasks.Task.Run(() =>
            {
                LoadCommonErrors();
                LoadDictionaries();
                LoadCompoundWords();
            });
        }

        private void LoadDictionaries()
        {
            var loadTasks = new[]
            {
                System.Threading.Tasks.Task.Run(() => LoadDictionary(DictionaryType.KhongDau, "kdau.txt")),
                System.Threading.Tasks.Task.Run(() => LoadDictionary(DictionaryType.Unicode, "uni.txt")),
                System.Threading.Tasks.Task.Run(() => LoadDictionary(DictionaryType.VNI, "vni.txt")),
                System.Threading.Tasks.Task.Run(() => LoadDictionary(DictionaryType.ToHop, "tohop.txt")),
                System.Threading.Tasks.Task.Run(() => LoadDictionary(DictionaryType.User, "users.txt"))
            };

            System.Threading.Tasks.Task.WaitAll(loadTasks);
        }

        private void LoadDictionary(DictionaryType type, string fileName)
        {
            var filePath = Path.Combine(_basePath, fileName);
            if (!File.Exists(filePath)) return;

            var words = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            try
            {
                using (var reader = new StreamReader(filePath, Encoding.UTF8))
                {
                    string line;
                    while ((line = reader.ReadLine()) != null)
                    {
                        line = line.Trim().ToLowerInvariant();
                        if (!string.IsNullOrEmpty(line))
                        {
                            words.Add(line);
                        }
                    }
                }

                _dictionaries[type] = words;
            }
            catch (Exception ex)
            {
                // Log error or show message
                Console.WriteLine($"Error loading dictionary {fileName}: {ex.Message}");
            }
        }

        private void LoadCommonErrors()
        {
            // Common Vietnamese typing errors
            var errors = new Dictionary<string, string>
            {
                {"hok", "học"}, {"mk", "mình"}, {"dc", "được"}, {"ko", "không"},
                {"vs", "với"}, {"nv", "như vậy"}, {"tl", "trả lời"}, {"nt", "nhắn tin"},
                {"bn", "bạn"}, {"mọi ng", "mọi người"}, {"ng", "người"}, {"k", "không"},
                {"j", "gì"}, {"đc", "được"}, {"r", "rồi"}, {"cx", "cũng"},
                {"thjk", "thực hiện"}, {"bt", "bài tập"}, {"hs", "học sinh"},
                {"gv", "giáo viên"}, {"hv", "học viên"}, {"sv", "sinh viên"}
            };

            foreach (var error in errors)
            {
                _commonErrors[error.Key.ToLowerInvariant()] = error.Value;
            }
        }

        private void LoadCompoundWords()
        {
            // Option 1: Load from file if exists
            var compoundPath = Path.Combine(_basePath, "compound_words.txt");
            if (File.Exists(compoundPath))
            {
                LoadCompoundWordsFromFile(compoundPath);
            }
            else
            {
                // Option 2: Create basic compound word patterns
                CreateBasicCompoundPatterns();
            }
        }

        private void LoadCompoundWordsFromFile(string filePath)
        {
            try
            {
                using (var reader = new StreamReader(filePath, Encoding.UTF8))
                {
                    string line;
                    while ((line = reader.ReadLine()) != null)
                    {
                        var parts = line.Split(',');
                        if (parts.Length >= 2)
                        {
                            var key = parts[0].Trim().ToLowerInvariant();
                            if (!_compoundWords.ContainsKey(key))
                            {
                                _compoundWords[key] = new HashSet<string>();
                            }

                            for (int i = 1; i < parts.Length; i++)
                            {
                                _compoundWords[key].Add(parts[i].Trim().ToLowerInvariant());
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading compound words: {ex.Message}");
            }
        }

        //private void CreateBasicCompoundPatterns()
        //{
        //    // Basic Vietnamese compound word patterns
        //    var patterns = new Dictionary<string, string[]>
        //    {
        //        {"bán", new[] {"bánh", "buôn", "lẻ", "sỉ"}},
        //        {"học", new[] {"sinh", "viện", "bổng", "phí", "tập"}},
        //        {"làm", new[] {"việc", "ăn", "bài", "tập"}},
        //        {"nhà", new[] {"hàng", "máy", "thờ", "kho", "bếp"}},
        //        {"xe", new[] {"máy", "hơi", "đạp", "buýt", "tải"}},
        //        {"máy", new[] {"tính", "bay", "giặt", "lạnh"}},
        //        {"phòng", new[] {"khách", "ngủ", "tắm", "ăn", "học"}}
        //    };

        //    foreach (var pattern in patterns)
        //    {
        //        _compoundWords[pattern.Key] = new HashSet<string>(pattern.Value);
        //    }
        //}
        private void CreateBasicCompoundPatterns()
        {
            string filePath = Path.Combine(_basePath, "compoundWords.json");
            
            if (!File.Exists(filePath))
            {
                throw new FileNotFoundException($"Compound words file not found: {filePath}");
            }

            string jsonContent = File.ReadAllText(filePath);
            var patterns = JsonConvert.DeserializeObject<Dictionary<string, string[]>>(jsonContent);

            foreach (var pattern in patterns)
            {
                _compoundWords[pattern.Key] = new HashSet<string>(pattern.Value);
            }
        }
        public async Task<SpellCheckResult> CheckSpellingAsync(Range range, SpellCheckSettings settings,
                                                              IProgress<SpellCheckProgress> progress = null)
        {
            var startTime = DateTime.Now;
            var result = new SpellCheckResult { StartTime = startTime };

            return await System.Threading.Tasks.Task.Run(() =>
            {
                try
                {
                    var words = GetWordsFromRange(range);
                    result.TotalWords = words.Count;

                    var batchSize = Math.Max(50, words.Count / 20); // Dynamic batch size
                    var processed = 0;

                    for (int i = 0; i < words.Count; i += batchSize)
                    {
                        var batch = words.Skip(i).Take(batchSize).ToList();

                        Parallel.ForEach(batch, wordRange =>
                        {
                            if (CheckAndHighlightWord(wordRange, settings))
                            {
                                //System.Threading.Interlocked.Increment(ref result.ErrorCount);
                                int errorCount = result.ErrorCount;
                                System.Threading.Interlocked.Increment(ref errorCount);
                                result.ErrorCount = errorCount;
                            }
                        });

                        processed += batch.Count;
                        progress?.Report(new SpellCheckProgress
                        {
                            Processed = processed,
                            Total = result.TotalWords,
                            Percentage = (processed * 100) / result.TotalWords
                        });

                        // Allow UI updates
                        System.Windows.Forms.Application.DoEvents();
                    }

                    result.EndTime = DateTime.Now;
                    result.ElapsedTime = result.EndTime - result.StartTime;
                    result.WordsPerSecond = result.TotalWords / result.ElapsedTime.TotalSeconds;

                    return result;
                }
                catch (Exception ex)
                {
                    result.Error = ex.Message;
                    return result;
                }
            });
        }

        private List<Range> GetWordsFromRange(Range range)
        {
            var words = new List<Range>();

            foreach (Range word in range.Words)
            {
                words.Add(word);
            }

            return words;
        }

        private bool CheckAndHighlightWord(Range wordRange, SpellCheckSettings settings)
        {
            try
            {
                var text = wordRange.Text?.Trim().ToLowerInvariant() ?? "";

                // Skip empty or whitespace
                if (string.IsNullOrWhiteSpace(text)) return false;

                // Check for apostrophe (likely error)
                if (ApostropheRegex.IsMatch(text))
                {
                    wordRange.HighlightColorIndex = WdColorIndex.wdGray25;
                    return true;
                }

                // Clean the word
                var cleanWord = SymbolRegex.Replace(text, "");
                if (string.IsNullOrEmpty(cleanWord)) return false;

                // Check if it's a valid Vietnamese word
                if (!VietnameseWordRegex.IsMatch(cleanWord)) return false;

                // Check with cache first
                if (_wordCache.TryGetValue(cleanWord, out bool isValid))
                {
                    if (!isValid)
                    {
                        wordRange.HighlightColorIndex = WdColorIndex.wdYellow;
                        return true;
                    }
                    return false;
                }

                // Perform actual spell check
                bool isCorrect = CheckWordSpelling(cleanWord, settings);
                _wordCache[cleanWord] = isCorrect;

                if (!isCorrect)
                {
                    wordRange.HighlightColorIndex = WdColorIndex.wdYellow;
                    return true;
                }

                return false;
            }
            catch
            {
                return false;
            }
        }

        private bool CheckWordSpelling(string word, SpellCheckSettings settings)
        {
            // Check common errors first
            if (settings.EnableCommonErrorCorrection && _commonErrors.ContainsKey(word))
            {
                return false; // It's a common error
            }

            // Check in enabled dictionaries
            if (CheckInDictionaries(word, settings))
            {
                return true;
            }

            // Check compound words if enabled
            if (settings.EnableCompoundWordDetection && CheckCompoundWord(word))
            {
                return true;
            }

            return false;
        }

        private bool CheckInDictionaries(string word, SpellCheckSettings settings)
        {
            var dictionariesToCheck = new List<DictionaryType> { DictionaryType.KhongDau };

            if (settings.CheckUnicode) dictionariesToCheck.Add(DictionaryType.Unicode);
            if (settings.CheckVNI) dictionariesToCheck.Add(DictionaryType.VNI);
            if (settings.CheckCompound) dictionariesToCheck.Add(DictionaryType.ToHop);
            if (settings.CheckUserDict) dictionariesToCheck.Add(DictionaryType.User);

            return dictionariesToCheck.Any(dictType =>
                _dictionaries.TryGetValue(dictType, out var dict) && dict.Contains(word));
        }

        private bool CheckCompoundWord(string word)
        {
            if (word.Length < 4) return false;

            // Method 1: Check predefined compound patterns
            foreach (var pattern in _compoundWords)
            {
                if (word.StartsWith(pattern.Key))
                {
                    var remaining = word.Substring(pattern.Key.Length);
                    if (pattern.Value.Contains(remaining))
                    {
                        return true;
                    }
                }
            }

            // Method 2: Try to split the word and check parts
            for (int i = 2; i <= word.Length - 2; i++)
            {
                var part1 = word.Substring(0, i);
                var part2 = word.Substring(i);

                if (IsWordInAnyDictionary(part1) && IsWordInAnyDictionary(part2))
                {
                    return true;
                }
            }

            return false;
        }

        private bool IsWordInAnyDictionary(string word)
        {
            return _dictionaries.Values.Any(dict => dict.Contains(word));
        }

        public void ReloadDictionaries()
        {
            _wordCache.Clear();
            LoadDictionaries();
        }

        public void ClearCache()
        {
            _wordCache.Clear();
        }
    }

    // Supporting classes
    public enum DictionaryType
    {
        KhongDau = 0,
        Unicode = 1,
        VNI = 2,
        ToHop = 3,
        User = 4
    }

    public class SpellCheckSettings
    {
        public bool CheckUnicode { get; set; } = true;
        public bool CheckVNI { get; set; } = true;
        public bool CheckCompound { get; set; } = true;
        public bool CheckUserDict { get; set; } = true;
        public bool EnableCompoundWordDetection { get; set; } = true;
        public bool EnableCommonErrorCorrection { get; set; } = true;
    }

    public class SpellCheckResult
    {
        public DateTime StartTime { get; set; }
        public DateTime EndTime { get; set; }
        public TimeSpan ElapsedTime { get; set; }
        public int TotalWords { get; set; }
        public int ErrorCount { get; set; }
        public double WordsPerSecond { get; set; }
        public string Error { get; set; }
    }

    public class SpellCheckProgress
    {
        public int Processed { get; set; }
        public int Total { get; set; }
        public int Percentage { get; set; }
    }

    // Simple progress form
    public partial class ProgressForm : Form
    {
        private ProgressBar progressBar;
        private Label lblStatus;

        public ProgressForm()
        {
            InitializeComponent();
        }

        private void InitializeComponent()
        {
            this.progressBar = new ProgressBar();
            this.lblStatus = new Label();
            this.SuspendLayout();

            // progressBar
            this.progressBar.Location = new System.Drawing.Point(12, 12);
            this.progressBar.Size = new System.Drawing.Size(300, 23);

            // lblStatus
            this.lblStatus.Location = new System.Drawing.Point(12, 45);
            this.lblStatus.Size = new System.Drawing.Size(300, 23);
            this.lblStatus.Text = "Đang kiểm tra chính tả...";

            // ProgressForm
            this.ClientSize = new System.Drawing.Size(324, 80);
            this.Controls.Add(this.progressBar);
            this.Controls.Add(this.lblStatus);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Text = "Kiểm tra chính tả";
            this.ResumeLayout(false);
        }

        public void UpdateProgress(int percentage, string status = null)
        {
            if (InvokeRequired)
            {
                Invoke(new Action<int, string>(UpdateProgress), percentage, status);
                return;
            }

            progressBar.Value = Math.Min(percentage, 100);
            if (!string.IsNullOrEmpty(status))
            {
                lblStatus.Text = status;
            }
        }
    }
}
