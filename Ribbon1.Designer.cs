using Microsoft.Office.Tools.Ribbon;
using System;

namespace TextAutomation
{
    partial class Ribbon1 : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        public Ribbon1()
            : base(Globals.Factory.GetRibbonFactory())
        {
            InitializeComponent();
        }

        //protected void refreshButton()
        //{
        //    //Microsoft.Office.Core.IRibbonUI.InvalidateControl(this.btnDelOld.Id);
        //    Globals.Ribbons[0].InvalidateControl(this.btnDelOld.Id);
        //}
        /// <summary> 
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Component Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            Microsoft.Office.Tools.Ribbon.RibbonDialogLauncher ribbonDialogLauncherImpl1 = this.Factory.CreateRibbonDialogLauncher();
            Microsoft.Office.Tools.Ribbon.RibbonDialogLauncher ribbonDialogLauncherImpl2 = this.Factory.CreateRibbonDialogLauncher();
            this.tab1 = this.Factory.CreateRibbonTab();
            this.groupDocument = this.Factory.CreateRibbonGroup();
            this.btnFormats = this.Factory.CreateRibbonSplitButton();
            this.btnLeft2Justify = this.Factory.CreateRibbonButton();
            this.btnListToText = this.Factory.CreateRibbonButton();
            this.btnPageA4 = this.Factory.CreateRibbonButton();
            this.galleryFont = this.Factory.CreateRibbonGallery();
            this.galleryPage = this.Factory.CreateRibbonGallery();
            this.btnDocumentConfig = this.Factory.CreateRibbonButton();
            this.btnCleanGroup = this.Factory.CreateRibbonSplitButton();
            this.btnClearPara = this.Factory.CreateRibbonSplitButton();
            this.btnClearParaBlank = this.Factory.CreateRibbonButton();
            this.btnClearParaSpcBefore = this.Factory.CreateRibbonButton();
            this.btnClearParaSpcAfter = this.Factory.CreateRibbonButton();
            this.btnClearParaMultispace = this.Factory.CreateRibbonButton();
            this.button4 = this.Factory.CreateRibbonButton();
            this.button5 = this.Factory.CreateRibbonButton();
            this.button6 = this.Factory.CreateRibbonButton();
            this.btnClearHighlight = this.Factory.CreateRibbonButton();
            this.btnClearLevel = this.Factory.CreateRibbonButton();
            this.btnClearSession = this.Factory.CreateRibbonButton();
            this.btnRemoveShadow = this.Factory.CreateRibbonButton();
            this.btnCleanHeading = this.Factory.CreateRibbonButton();
            this.btnTableGroup = this.Factory.CreateRibbonSplitButton();
            this.btnTablesFittopage = this.Factory.CreateRibbonButton();
            this.btnTablesFitContent = this.Factory.CreateRibbonButton();
            this.btnTablesConvertToTab = this.Factory.CreateRibbonButton();
            this.btnTablesConvertToPara = this.Factory.CreateRibbonButton();
            this.btnTableSetDefaultBorder = this.Factory.CreateRibbonButton();
            this.btnTableSetDefaultTable = this.Factory.CreateRibbonButton();
            this.btnTableRemoveEmptyRow = this.Factory.CreateRibbonButton();
            this.btnTableHeader = this.Factory.CreateRibbonButton();
            this.btnTableAdvance = this.Factory.CreateRibbonButton();
            this.btnCloseAll = this.Factory.CreateRibbonButton();
            this.btnFixOrphans = this.Factory.CreateRibbonButton();
            this.btnTabQuick = this.Factory.CreateRibbonSplitButton();
            this.btnTabDotRight = this.Factory.CreateRibbonButton();
            this.btnTabFix = this.Factory.CreateRibbonButton();
            this.separator2 = this.Factory.CreateRibbonSeparator();
            this.chkTabTypeNone = this.Factory.CreateRibbonCheckBox();
            this.chkTabTypeDotted = this.Factory.CreateRibbonCheckBox();
            this.chkTabTypeDash = this.Factory.CreateRibbonCheckBox();
            this.chkTabTypeLine = this.Factory.CreateRibbonCheckBox();
            this.separator1 = this.Factory.CreateRibbonSeparator();
            this.chkTabAlignLeft = this.Factory.CreateRibbonCheckBox();
            this.chkTabAlignCenter = this.Factory.CreateRibbonCheckBox();
            this.chkTabAlignRight = this.Factory.CreateRibbonCheckBox();
            this.separator3 = this.Factory.CreateRibbonSeparator();
            this.chkTabClearOld = this.Factory.CreateRibbonCheckBox();
            this.grMucluc = this.Factory.CreateRibbonGroup();
            this.btnInsertFooter = this.Factory.CreateRibbonSplitButton();
            this.btnPageNumberFN = this.Factory.CreateRibbonButton();
            this.btnPageNumberFL = this.Factory.CreateRibbonButton();
            this.btnPageNumberHN = this.Factory.CreateRibbonButton();
            this.btnPageNumberHL = this.Factory.CreateRibbonButton();
            this.separator4 = this.Factory.CreateRibbonSeparator();
            this.btnPageNumberCover = this.Factory.CreateRibbonGallery();
            this.btnPageNumberCoverFirst = this.Factory.CreateRibbonCheckBox();
            this.galleryWorkflows = this.Factory.CreateRibbonGallery();
            this.btnWFconfig = this.Factory.CreateRibbonButton();
            this.btnWF_AddReference = this.Factory.CreateRibbonButton();
            this.galleryStyles = this.Factory.CreateRibbonGallery();
            this.btnStylesCreate = this.Factory.CreateRibbonButton();
            this.btnStyleConfig = this.Factory.CreateRibbonButton();
            this.btnStyleAdd = this.Factory.CreateRibbonButton();
            this.spellChecking = this.Factory.CreateRibbonGroup();
            this.btn_SpellAll = this.Factory.CreateRibbonButton();
            this.chk_list_dict = this.Factory.CreateRibbonMenu();
            this.chk_uni = this.Factory.CreateRibbonCheckBox();
            this.chk_vni = this.Factory.CreateRibbonCheckBox();
            this.chk_tohop = this.Factory.CreateRibbonCheckBox();
            this.chk_UserDict = this.Factory.CreateRibbonCheckBox();
            this.btn_CleanAll = this.Factory.CreateRibbonButton();
            this.chkAutoMargin = this.Factory.CreateRibbonCheckBox();
            this.tab1.SuspendLayout();
            this.groupDocument.SuspendLayout();
            this.grMucluc.SuspendLayout();
            this.spellChecking.SuspendLayout();
            this.SuspendLayout();
            // 
            // tab1
            // 
            this.tab1.ControlId.ControlIdType = Microsoft.Office.Tools.Ribbon.RibbonControlIdType.Office;
            this.tab1.Groups.Add(this.groupDocument);
            this.tab1.Groups.Add(this.grMucluc);
            this.tab1.Groups.Add(this.spellChecking);
            this.tab1.Label = "TabAddIns";
            this.tab1.Name = "tab1";
            // 
            // groupDocument
            // 
            this.groupDocument.DialogLauncher = ribbonDialogLauncherImpl1;
            this.groupDocument.Items.Add(this.btnFormats);
            this.groupDocument.Items.Add(this.btnCleanGroup);
            this.groupDocument.Items.Add(this.btnTableGroup);
            this.groupDocument.Items.Add(this.btnCloseAll);
            this.groupDocument.Items.Add(this.btnFixOrphans);
            this.groupDocument.Items.Add(this.btnTabQuick);
            this.groupDocument.Label = "Document";
            this.groupDocument.Name = "groupDocument";
            this.groupDocument.DialogLauncherClick += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.groupDocument_DialogLauncherClick);
            // 
            // btnFormats
            // 
            this.btnFormats.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnFormats.Items.Add(this.btnLeft2Justify);
            this.btnFormats.Items.Add(this.btnListToText);
            this.btnFormats.Items.Add(this.btnPageA4);
            this.btnFormats.Items.Add(this.chkAutoMargin);
            this.btnFormats.Items.Add(this.galleryFont);
            this.btnFormats.Items.Add(this.galleryPage);
            this.btnFormats.Items.Add(this.btnDocumentConfig);
            this.btnFormats.Label = "Định dạng";
            this.btnFormats.Name = "btnFormats";
            this.btnFormats.OfficeImageId = "RevealFormatting";
            this.btnFormats.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.splitButton1_Click);
            // 
            // btnLeft2Justify
            // 
            this.btnLeft2Justify.Label = "Left -> Justify";
            this.btnLeft2Justify.Name = "btnLeft2Justify";
            this.btnLeft2Justify.OfficeImageId = "AlignJustifyMenu";
            this.btnLeft2Justify.ShowImage = true;
            this.btnLeft2Justify.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnLeft2Justify_Click);
            // 
            // btnListToText
            // 
            this.btnListToText.Label = "List to text";
            this.btnListToText.Name = "btnListToText";
            this.btnListToText.OfficeImageId = "NumberingGalleryWord";
            this.btnListToText.ShowImage = true;
            this.btnListToText.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnListToText_Click);
            // 
            // btnPageA4
            // 
            this.btnPageA4.Description = "Thiết lập toàn bộ trang về kích thước A4, Lề: 2,2,3,2cm";
            this.btnPageA4.Label = "Chuẩn A4";
            this.btnPageA4.Name = "btnPageA4";
            this.btnPageA4.OfficeImageId = "DocumentTemplate";
            this.btnPageA4.ShowImage = true;
            this.btnPageA4.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPageA4_Click);
            // 
            // galleryFont
            // 
            this.galleryFont.Label = "Văn bản";
            this.galleryFont.Name = "galleryFont";
            this.galleryFont.OfficeImageId = "ChangeStylesMenu";
            this.galleryFont.ShowImage = true;
            this.galleryFont.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.galleryFont_Click);
            // 
            // galleryPage
            // 
            this.galleryPage.Label = "Trang";
            this.galleryPage.Name = "galleryPage";
            this.galleryPage.OfficeImageId = "PageOrientationPortraitLandscape";
            this.galleryPage.ShowImage = true;
            this.galleryPage.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.galleryPage_Click);
            // 
            // btnDocumentConfig
            // 
            this.btnDocumentConfig.Label = "Config";
            this.btnDocumentConfig.Name = "btnDocumentConfig";
            this.btnDocumentConfig.OfficeImageId = "ShowCustomPropertiesPage";
            this.btnDocumentConfig.ShowImage = true;
            this.btnDocumentConfig.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.groupDocument_DialogLauncherClick);
            // 
            // btnCleanGroup
            // 
            this.btnCleanGroup.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnCleanGroup.Items.Add(this.btnClearPara);
            this.btnCleanGroup.Items.Add(this.btnClearHighlight);
            this.btnCleanGroup.Items.Add(this.btnClearLevel);
            this.btnCleanGroup.Items.Add(this.btnClearSession);
            this.btnCleanGroup.Items.Add(this.btnRemoveShadow);
            this.btnCleanGroup.Items.Add(this.btnCleanHeading);
            this.btnCleanGroup.ItemSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnCleanGroup.Label = "Cleaning";
            this.btnCleanGroup.Name = "btnCleanGroup";
            this.btnCleanGroup.OfficeImageId = "NewView";
            // 
            // btnClearPara
            // 
            this.btnClearPara.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnClearPara.Items.Add(this.btnClearParaBlank);
            this.btnClearPara.Items.Add(this.btnClearParaSpcBefore);
            this.btnClearPara.Items.Add(this.btnClearParaSpcAfter);
            this.btnClearPara.Items.Add(this.btnClearParaMultispace);
            this.btnClearPara.Items.Add(this.button4);
            this.btnClearPara.Items.Add(this.button5);
            this.btnClearPara.Items.Add(this.button6);
            this.btnClearPara.Label = "Paragraph";
            this.btnClearPara.Name = "btnClearPara";
            // 
            // btnClearParaBlank
            // 
            this.btnClearParaBlank.Label = "Clear Blank Paragraph";
            this.btnClearParaBlank.Name = "btnClearParaBlank";
            this.btnClearParaBlank.ShowImage = true;
            // 
            // btnClearParaSpcBefore
            // 
            this.btnClearParaSpcBefore.Label = "Clear Spacing Before";
            this.btnClearParaSpcBefore.Name = "btnClearParaSpcBefore";
            this.btnClearParaSpcBefore.ShowImage = true;
            // 
            // btnClearParaSpcAfter
            // 
            this.btnClearParaSpcAfter.Label = "Clear Spacing After";
            this.btnClearParaSpcAfter.Name = "btnClearParaSpcAfter";
            this.btnClearParaSpcAfter.ShowImage = true;
            // 
            // btnClearParaMultispace
            // 
            this.btnClearParaMultispace.Label = "Clear Multi space";
            this.btnClearParaMultispace.Name = "btnClearParaMultispace";
            this.btnClearParaMultispace.ScreenTip = "Lef/right/inside/all";
            this.btnClearParaMultispace.ShowImage = true;
            // 
            // button4
            // 
            this.button4.Label = "Clear indent";
            this.button4.Name = "button4";
            this.button4.ShowImage = true;
            // 
            // button5
            // 
            this.button5.Label = "button5";
            this.button5.Name = "button5";
            this.button5.ShowImage = true;
            // 
            // button6
            // 
            this.button6.Label = "button6";
            this.button6.Name = "button6";
            this.button6.ShowImage = true;
            // 
            // btnClearHighlight
            // 
            this.btnClearHighlight.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnClearHighlight.Label = "Clear Highlight";
            this.btnClearHighlight.Name = "btnClearHighlight";
            this.btnClearHighlight.OfficeImageId = "TextHighlightColorPicker";
            this.btnClearHighlight.ScreenTip = "Clear Highligh";
            this.btnClearHighlight.ShowImage = true;
            this.btnClearHighlight.SuperTip = "Xóa toàn bộ highligh ";
            this.btnClearHighlight.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnClearHighlight_Click);
            // 
            // btnClearLevel
            // 
            this.btnClearLevel.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnClearLevel.Label = "Clear Level";
            this.btnClearLevel.Name = "btnClearLevel";
            this.btnClearLevel.OfficeImageId = "OutlineGroupMenu";
            this.btnClearLevel.ScreenTip = "Clear Leveling";
            this.btnClearLevel.ShowImage = true;
            this.btnClearLevel.SuperTip = "Đặt toàn bộ leveling về văn bản thường. (Không áp dụng được cho Heading style)";
            this.btnClearLevel.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnClearLevel_Click);
            // 
            // btnClearSession
            // 
            this.btnClearSession.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnClearSession.Label = "Clear Sections";
            this.btnClearSession.Name = "btnClearSession";
            this.btnClearSession.OfficeImageId = "FieldChooser";
            this.btnClearSession.ScreenTip = "Clear Section";
            this.btnClearSession.ShowImage = true;
            this.btnClearSession.SuperTip = "Nối toàn bộ văn bản thành 1 section";
            this.btnClearSession.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnClearSession_Click);
            // 
            // btnRemoveShadow
            // 
            this.btnRemoveShadow.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnRemoveShadow.Label = "Clear Shadow";
            this.btnRemoveShadow.Name = "btnRemoveShadow";
            this.btnRemoveShadow.OfficeImageId = "MailMergeHighlightMergeFields";
            this.btnRemoveShadow.ScreenTip = "Clear Shadow";
            this.btnRemoveShadow.ShowImage = true;
            this.btnRemoveShadow.SuperTip = "Bỏ hiệu ứng nền trắng cho chữ.";
            this.btnRemoveShadow.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnRemoveShadow_Click);
            // 
            // btnCleanHeading
            // 
            this.btnCleanHeading.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnCleanHeading.Description = "Chuyển toàn bộ heading về dạng văn bản thường";
            this.btnCleanHeading.Label = "Clean Heading";
            this.btnCleanHeading.Name = "btnCleanHeading";
            this.btnCleanHeading.OfficeImageId = "NewJournalEntry";
            this.btnCleanHeading.ShowImage = true;
            this.btnCleanHeading.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnCleanHeading_Click);
            // 
            // btnTableGroup
            // 
            this.btnTableGroup.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnTableGroup.Items.Add(this.btnTablesFittopage);
            this.btnTableGroup.Items.Add(this.btnTablesFitContent);
            this.btnTableGroup.Items.Add(this.btnTablesConvertToTab);
            this.btnTableGroup.Items.Add(this.btnTablesConvertToPara);
            this.btnTableGroup.Items.Add(this.btnTableSetDefaultBorder);
            this.btnTableGroup.Items.Add(this.btnTableSetDefaultTable);
            this.btnTableGroup.Items.Add(this.btnTableRemoveEmptyRow);
            this.btnTableGroup.Items.Add(this.btnTableHeader);
            this.btnTableGroup.Items.Add(this.btnTableAdvance);
            this.btnTableGroup.Label = "Table";
            this.btnTableGroup.Name = "btnTableGroup";
            this.btnTableGroup.OfficeImageId = "TableAutoFormat";
            // 
            // btnTablesFittopage
            // 
            this.btnTablesFittopage.Label = "Fit to page";
            this.btnTablesFittopage.Name = "btnTablesFittopage";
            this.btnTablesFittopage.OfficeImageId = "TableAutoFitWindow";
            this.btnTablesFittopage.ShowImage = true;
            this.btnTablesFittopage.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTablesFittopage_Click);
            // 
            // btnTablesFitContent
            // 
            this.btnTablesFitContent.Label = "Fit Content";
            this.btnTablesFitContent.Name = "btnTablesFitContent";
            this.btnTablesFitContent.OfficeImageId = "TableAutoFitContents";
            this.btnTablesFitContent.ShowImage = true;
            this.btnTablesFitContent.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTablesFitContent_Click);
            // 
            // btnTablesConvertToTab
            // 
            this.btnTablesConvertToTab.Label = "Convert to text(Tab)";
            this.btnTablesConvertToTab.Name = "btnTablesConvertToTab";
            this.btnTablesConvertToTab.OfficeImageId = "PivotTableOlapConvertToFormulas";
            this.btnTablesConvertToTab.ShowImage = true;
            this.btnTablesConvertToTab.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTablesConvertToTab_Click);
            // 
            // btnTablesConvertToPara
            // 
            this.btnTablesConvertToPara.Label = "Convert to text (paragraph)";
            this.btnTablesConvertToPara.Name = "btnTablesConvertToPara";
            this.btnTablesConvertToPara.OfficeImageId = "ConvertTableToText";
            this.btnTablesConvertToPara.ShowImage = true;
            this.btnTablesConvertToPara.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTablesConvertToPara_Click);
            // 
            // btnTableSetDefaultBorder
            // 
            this.btnTableSetDefaultBorder.Label = "Set Default Border";
            this.btnTableSetDefaultBorder.Name = "btnTableSetDefaultBorder";
            this.btnTableSetDefaultBorder.OfficeImageId = "BordersAll";
            this.btnTableSetDefaultBorder.ShowImage = true;
            this.btnTableSetDefaultBorder.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTableSetDefaultBorder_Click);
            // 
            // btnTableSetDefaultTable
            // 
            this.btnTableSetDefaultTable.Label = "Reset to Default table";
            this.btnTableSetDefaultTable.Name = "btnTableSetDefaultTable";
            this.btnTableSetDefaultTable.OfficeImageId = "FilePublishExcelServices";
            this.btnTableSetDefaultTable.ShowImage = true;
            this.btnTableSetDefaultTable.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTableSetDefaultTable_Click);
            // 
            // btnTableRemoveEmptyRow
            // 
            this.btnTableRemoveEmptyRow.Label = "Remove Empty row";
            this.btnTableRemoveEmptyRow.Name = "btnTableRemoveEmptyRow";
            this.btnTableRemoveEmptyRow.OfficeImageId = "TableRowsDelete";
            this.btnTableRemoveEmptyRow.ShowImage = true;
            // 
            // btnTableHeader
            // 
            this.btnTableHeader.Label = "Set first row is Bold";
            this.btnTableHeader.Name = "btnTableHeader";
            this.btnTableHeader.ShowImage = true;
            // 
            // btnTableAdvance
            // 
            this.btnTableAdvance.Label = "Advance";
            this.btnTableAdvance.Name = "btnTableAdvance";
            this.btnTableAdvance.ShowImage = true;
            // 
            // btnCloseAll
            // 
            this.btnCloseAll.Label = "Close All";
            this.btnCloseAll.Name = "btnCloseAll";
            this.btnCloseAll.OfficeImageId = "TableOfContentsRemove";
            this.btnCloseAll.ShowImage = true;
            this.btnCloseAll.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnCloseAll_Click);
            // 
            // btnFixOrphans
            // 
            this.btnFixOrphans.Label = "Sửa chữ mồ côi";
            this.btnFixOrphans.Name = "btnFixOrphans";
            this.btnFixOrphans.OfficeImageId = "ParagraphDialog";
            this.btnFixOrphans.ShowImage = true;
            this.btnFixOrphans.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnFixOrphans_Click);
            // 
            // btnTabQuick
            // 
            this.btnTabQuick.Items.Add(this.btnTabDotRight);
            this.btnTabQuick.Items.Add(this.btnTabFix);
            this.btnTabQuick.Items.Add(this.separator2);
            this.btnTabQuick.Items.Add(this.chkTabTypeNone);
            this.btnTabQuick.Items.Add(this.chkTabTypeDotted);
            this.btnTabQuick.Items.Add(this.chkTabTypeDash);
            this.btnTabQuick.Items.Add(this.chkTabTypeLine);
            this.btnTabQuick.Items.Add(this.separator1);
            this.btnTabQuick.Items.Add(this.chkTabAlignLeft);
            this.btnTabQuick.Items.Add(this.chkTabAlignCenter);
            this.btnTabQuick.Items.Add(this.chkTabAlignRight);
            this.btnTabQuick.Items.Add(this.separator3);
            this.btnTabQuick.Items.Add(this.chkTabClearOld);
            this.btnTabQuick.Label = "Tab dot right";
            this.btnTabQuick.Name = "btnTabQuick";
            this.btnTabQuick.OfficeImageId = "OutlineDashesGallery";
            this.btnTabQuick.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTabDotRight_Click_1);
            // 
            // btnTabDotRight
            // 
            this.btnTabDotRight.Label = "Tab dot right";
            this.btnTabDotRight.Name = "btnTabDotRight";
            this.btnTabDotRight.OfficeImageId = "ObjectsAlignRight";
            this.btnTabDotRight.ScreenTip = "Thêm tab vào cuối dòng";
            this.btnTabDotRight.ShowImage = true;
            this.btnTabDotRight.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTabDotRight_Click_1);
            // 
            // btnTabFix
            // 
            this.btnTabFix.Label = "Dot 2 tab";
            this.btnTabFix.Name = "btnTabFix";
            this.btnTabFix.OfficeImageId = "BulletsAndNumberingBulletsDialog";
            this.btnTabFix.ScreenTip = "Sửa lỗi nhiều dấu chấm thủ công sang thành đặt tab phải cuối dòng";
            this.btnTabFix.ShowImage = true;
            this.btnTabFix.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTabFix_Click);
            // 
            // separator2
            // 
            this.separator2.Name = "separator2";
            // 
            // chkTabTypeNone
            // 
            this.chkTabTypeNone.Label = "None";
            this.chkTabTypeNone.Name = "chkTabTypeNone";
            this.chkTabTypeNone.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.chkTabType_Click);
            // 
            // chkTabTypeDotted
            // 
            this.chkTabTypeDotted.Checked = true;
            this.chkTabTypeDotted.Label = "Dotted";
            this.chkTabTypeDotted.Name = "chkTabTypeDotted";
            this.chkTabTypeDotted.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.chkTabType_Click);
            // 
            // chkTabTypeDash
            // 
            this.chkTabTypeDash.Label = "Dash";
            this.chkTabTypeDash.Name = "chkTabTypeDash";
            this.chkTabTypeDash.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.chkTabType_Click);
            // 
            // chkTabTypeLine
            // 
            this.chkTabTypeLine.Label = "Line";
            this.chkTabTypeLine.Name = "chkTabTypeLine";
            this.chkTabTypeLine.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.chkTabType_Click);
            // 
            // separator1
            // 
            this.separator1.Name = "separator1";
            // 
            // chkTabAlignLeft
            // 
            this.chkTabAlignLeft.Label = "Left";
            this.chkTabAlignLeft.Name = "chkTabAlignLeft";
            this.chkTabAlignLeft.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.chkTabAlign_Click);
            // 
            // chkTabAlignCenter
            // 
            this.chkTabAlignCenter.Label = "Center";
            this.chkTabAlignCenter.Name = "chkTabAlignCenter";
            this.chkTabAlignCenter.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.chkTabAlign_Click);
            // 
            // chkTabAlignRight
            // 
            this.chkTabAlignRight.Checked = true;
            this.chkTabAlignRight.Label = "Right";
            this.chkTabAlignRight.Name = "chkTabAlignRight";
            this.chkTabAlignRight.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.chkTabAlign_Click);
            // 
            // separator3
            // 
            this.separator3.Name = "separator3";
            // 
            // chkTabClearOld
            // 
            this.chkTabClearOld.Label = "Clear old tab";
            this.chkTabClearOld.Name = "chkTabClearOld";
            this.chkTabClearOld.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.chkTabClearOld_Click);
            // 
            // grMucluc
            // 
            this.grMucluc.DialogLauncher = ribbonDialogLauncherImpl2;
            this.grMucluc.Items.Add(this.btnInsertFooter);
            this.grMucluc.Items.Add(this.galleryWorkflows);
            this.grMucluc.Items.Add(this.galleryStyles);
            this.grMucluc.Label = "Mục lục tự động";
            this.grMucluc.Name = "grMucluc";
            this.grMucluc.DialogLauncherClick += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnManagement_Click);
            // 
            // btnInsertFooter
            // 
            this.btnInsertFooter.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnInsertFooter.Items.Add(this.btnPageNumberFN);
            this.btnInsertFooter.Items.Add(this.btnPageNumberFL);
            this.btnInsertFooter.Items.Add(this.btnPageNumberHN);
            this.btnInsertFooter.Items.Add(this.btnPageNumberHL);
            this.btnInsertFooter.Items.Add(this.separator4);
            this.btnInsertFooter.Items.Add(this.btnPageNumberCover);
            this.btnInsertFooter.Items.Add(this.btnPageNumberCoverFirst);
            this.btnInsertFooter.Label = "Page Number";
            this.btnInsertFooter.Name = "btnInsertFooter";
            this.btnInsertFooter.OfficeImageId = "PageNambersInFooterInsertGallery";
            // 
            // btnPageNumberFN
            // 
            this.btnPageNumberFN.Label = "Footer 1, 2, 3";
            this.btnPageNumberFN.Name = "btnPageNumberFN";
            this.btnPageNumberFN.OfficeImageId = "NumberListDefault";
            this.btnPageNumberFN.ShowImage = true;
            this.btnPageNumberFN.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPageNumberInsert_Click);
            // 
            // btnPageNumberFL
            // 
            this.btnPageNumberFL.Label = "Footer i, ii, iii";
            this.btnPageNumberFL.Name = "btnPageNumberFL";
            this.btnPageNumberFL.OfficeImageId = "Bullets";
            this.btnPageNumberFL.ShowImage = true;
            this.btnPageNumberFL.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPageNumberInsert_Click);
            // 
            // btnPageNumberHN
            // 
            this.btnPageNumberHN.Label = "Header 1, 2, 3";
            this.btnPageNumberHN.Name = "btnPageNumberHN";
            this.btnPageNumberHN.OfficeImageId = "NumberListDefault";
            this.btnPageNumberHN.ShowImage = true;
            this.btnPageNumberHN.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPageNumberInsert_Click);
            // 
            // btnPageNumberHL
            // 
            this.btnPageNumberHL.Label = "Header i, ii, iii";
            this.btnPageNumberHL.Name = "btnPageNumberHL";
            this.btnPageNumberHL.OfficeImageId = "Bullets";
            this.btnPageNumberHL.ShowImage = true;
            this.btnPageNumberHL.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPageNumberInsert_Click);
            // 
            // separator4
            // 
            this.separator4.Name = "separator4";
            // 
            // btnPageNumberCover
            // 
            this.btnPageNumberCover.ColumnCount = 4;
            this.btnPageNumberCover.ItemImageSize = new System.Drawing.Size(80, 120);
            this.btnPageNumberCover.Label = "Cover border";
            this.btnPageNumberCover.Name = "btnPageNumberCover";
            this.btnPageNumberCover.OfficeImageId = "PageBorderAndShadingDialog";
            this.btnPageNumberCover.ShowImage = true;
            this.btnPageNumberCover.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPageNumberCover_Click);
            // 
            // btnPageNumberCoverFirst
            // 
            this.btnPageNumberCoverFirst.Checked = true;
            this.btnPageNumberCoverFirst.Label = "Only first page";
            this.btnPageNumberCoverFirst.Name = "btnPageNumberCoverFirst";
            // 
            // galleryWorkflows
            // 
            this.galleryWorkflows.Buttons.Add(this.btnWFconfig);
            this.galleryWorkflows.Buttons.Add(this.btnWF_AddReference);
            this.galleryWorkflows.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.galleryWorkflows.Label = "Mục lục";
            this.galleryWorkflows.Name = "galleryWorkflows";
            this.galleryWorkflows.OfficeImageId = "TableIndexes";
            this.galleryWorkflows.ShowImage = true;
            this.galleryWorkflows.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.galleryWorkflows_Click);
            // 
            // btnWFconfig
            // 
            this.btnWFconfig.Label = "Config";
            this.btnWFconfig.Name = "btnWFconfig";
            this.btnWFconfig.OfficeImageId = "Preferences";
            this.btnWFconfig.ScreenTip = "Cài đặt";
            this.btnWFconfig.ShowImage = true;
            this.btnWFconfig.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnManagement_Click);
            // 
            // btnWF_AddReference
            // 
            this.btnWF_AddReference.Label = "Chèn Mục lục vào bài";
            this.btnWF_AddReference.Name = "btnWF_AddReference";
            this.btnWF_AddReference.OfficeImageId = "ApplyStylesPane";
            this.btnWF_AddReference.ShowImage = true;
            this.btnWF_AddReference.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnWF_AddReference_Click);
            // 
            // galleryStyles
            // 
            this.galleryStyles.Buttons.Add(this.btnStylesCreate);
            this.galleryStyles.Buttons.Add(this.btnStyleConfig);
            this.galleryStyles.Buttons.Add(this.btnStyleAdd);
            this.galleryStyles.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.galleryStyles.Label = "Styles";
            this.galleryStyles.Name = "galleryStyles";
            this.galleryStyles.OfficeImageId = "GroupStyles";
            this.galleryStyles.ShowImage = true;
            this.galleryStyles.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.galleryStyles_Click);
            // 
            // btnStylesCreate
            // 
            this.btnStylesCreate.Label = "Create Style";
            this.btnStylesCreate.Name = "btnStylesCreate";
            this.btnStylesCreate.OfficeImageId = "ChangeCaseGallery";
            this.btnStylesCreate.ShowImage = true;
            this.btnStylesCreate.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnAddStyle_Click);
            // 
            // btnStyleConfig
            // 
            this.btnStyleConfig.Label = "Config";
            this.btnStyleConfig.Name = "btnStyleConfig";
            this.btnStyleConfig.OfficeImageId = "Preferences";
            this.btnStyleConfig.ShowImage = true;
            this.btnStyleConfig.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnStyleConfig_Click);
            // 
            // btnStyleAdd
            // 
            this.btnStyleAdd.Label = "Add selection style";
            this.btnStyleAdd.Name = "btnStyleAdd";
            this.btnStyleAdd.OfficeImageId = "StylesPaneNewStyle";
            this.btnStyleAdd.ShowImage = true;
            this.btnStyleAdd.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnStyleAdd_Click);
            // 
            // spellChecking
            // 
            this.spellChecking.Items.Add(this.btn_SpellAll);
            this.spellChecking.Items.Add(this.chk_list_dict);
            this.spellChecking.Items.Add(this.btn_CleanAll);
            this.spellChecking.Label = "Chính tả";
            this.spellChecking.Name = "spellChecking";
            // 
            // btn_SpellAll
            // 
            this.btn_SpellAll.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btn_SpellAll.Label = "Kiểm tra";
            this.btn_SpellAll.Name = "btn_SpellAll";
            this.btn_SpellAll.OfficeImageId = "SpellingAndGrammar";
            this.btn_SpellAll.ShowImage = true;
            this.btn_SpellAll.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnSpellDocument_Click);
            // 
            // chk_list_dict
            // 
            this.chk_list_dict.Items.Add(this.chk_uni);
            this.chk_list_dict.Items.Add(this.chk_vni);
            this.chk_list_dict.Items.Add(this.chk_tohop);
            this.chk_list_dict.Items.Add(this.chk_UserDict);
            this.chk_list_dict.Label = "Bảng mã";
            this.chk_list_dict.Name = "chk_list_dict";
            this.chk_list_dict.OfficeImageId = "WordCount";
            this.chk_list_dict.ShowImage = true;
            // 
            // chk_uni
            // 
            this.chk_uni.Checked = true;
            this.chk_uni.Label = "Unicode";
            this.chk_uni.Name = "chk_uni";
            // 
            // chk_vni
            // 
            this.chk_vni.Label = "VNI window";
            this.chk_vni.Name = "chk_vni";
            // 
            // chk_tohop
            // 
            this.chk_tohop.Label = "Unicode tổ hợp";
            this.chk_tohop.Name = "chk_tohop";
            // 
            // chk_UserDict
            // 
            this.chk_UserDict.Checked = true;
            this.chk_UserDict.Label = "Khác";
            this.chk_UserDict.Name = "chk_UserDict";
            // 
            // btn_CleanAll
            // 
            this.btn_CleanAll.Label = "Bỏ đánh dấu";
            this.btn_CleanAll.Name = "btn_CleanAll";
            this.btn_CleanAll.OfficeImageId = "ClearFormatting";
            this.btn_CleanAll.ShowImage = true;
            this.btn_CleanAll.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnClearHighlight_Click);
            // 
            // chkAutoMargin
            // 
            this.chkAutoMargin.Label = "Auto Margin";
            this.chkAutoMargin.Name = "chkAutoMargin";
            this.chkAutoMargin.ScreenTip = "Tự động thay lề trái thành lề trên cho trang ngang, phù hợp với trang in";
            // 
            // Ribbon1
            // 
            this.Name = "Ribbon1";
            this.RibbonType = "Microsoft.Word.Document";
            this.Tabs.Add(this.tab1);
            this.Close += new System.EventHandler(this.Ribbon1_Close);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.Ribbon1_Load);
            this.tab1.ResumeLayout(false);
            this.tab1.PerformLayout();
            this.groupDocument.ResumeLayout(false);
            this.groupDocument.PerformLayout();
            this.grMucluc.ResumeLayout(false);
            this.grMucluc.PerformLayout();
            this.spellChecking.ResumeLayout(false);
            this.spellChecking.PerformLayout();
            this.ResumeLayout(false);

        }


        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab tab1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup grMucluc;
        internal Microsoft.Office.Tools.Ribbon.RibbonGallery galleryStyles;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnStylesCreate;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnStyleConfig;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnStyleAdd;
        internal Microsoft.Office.Tools.Ribbon.RibbonGallery galleryWorkflows;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnWFconfig;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupDocument;
        internal Microsoft.Office.Tools.Ribbon.RibbonSplitButton btnFormats;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnLeft2Justify;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnListToText;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnPageA4;
        internal Microsoft.Office.Tools.Ribbon.RibbonGallery galleryFont;
        internal Microsoft.Office.Tools.Ribbon.RibbonGallery galleryPage;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnClearHighlight;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnClearLevel;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnClearSession;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnRemoveShadow;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCleanHeading;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnTablesFittopage;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnTablesFitContent;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnTablesConvertToTab;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnTablesConvertToPara;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnTableSetDefaultBorder;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnTableSetDefaultTable;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnTableRemoveEmptyRow;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnTableHeader;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCloseAll;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnFixOrphans;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnWF_AddReference;
        private Microsoft.Office.Tools.Ribbon.RibbonButton btnTableAdvance;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup spellChecking;
        internal Microsoft.Office.Tools.Ribbon.RibbonMenu chk_list_dict;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox chk_uni;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox chk_vni;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox chk_tohop;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox chk_UserDict;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_SpellAll;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_CleanAll;
        internal Microsoft.Office.Tools.Ribbon.RibbonSplitButton btnTabQuick;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnTabDotRight;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox chkTabTypeNone;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox chkTabTypeDotted;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox chkTabTypeDash;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox chkTabTypeLine;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnTabFix;
        internal Microsoft.Office.Tools.Ribbon.RibbonSeparator separator1;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox chkTabAlignLeft;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox chkTabAlignCenter;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox chkTabAlignRight;
        internal Microsoft.Office.Tools.Ribbon.RibbonSeparator separator2;
        internal Microsoft.Office.Tools.Ribbon.RibbonSeparator separator3;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox chkTabClearOld;
        internal RibbonSplitButton btnInsertFooter;
        internal RibbonButton btnPageNumberFN;
        internal RibbonButton btnPageNumberFL;
        internal RibbonButton btnPageNumberHN;
        internal RibbonButton btnPageNumberHL;
        internal RibbonGallery btnPageNumberCover;
        internal RibbonSeparator separator4;
        internal RibbonCheckBox btnPageNumberCoverFirst;
        internal RibbonSplitButton btnCleanGroup;
        internal RibbonButton btnDocumentConfig;
        internal RibbonSplitButton btnTableGroup;
        internal RibbonSplitButton btnClearPara;
        internal RibbonButton btnClearParaBlank;
        internal RibbonButton btnClearParaSpcBefore;
        internal RibbonButton btnClearParaSpcAfter;
        internal RibbonButton btnClearParaMultispace;
        internal RibbonButton button4;
        internal RibbonButton button5;
        internal RibbonButton button6;
        internal RibbonCheckBox chkAutoMargin;
    }

    partial class ThisRibbonCollection
    {
        internal Ribbon1 Ribbon1
        {
            get { return this.GetRibbon<Ribbon1>(); }
        }
    }
}
