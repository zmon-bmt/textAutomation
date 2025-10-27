using Microsoft.Office.Interop.Word;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics.Eventing.Reader;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;


namespace TextAutomation
{
    
    
    public partial class appConfigUI : System.Windows.Window
    {
        private defaultConfig CurrentConfig => (defaultConfig)this.DataContext;

        public appConfigUI(defaultConfig config)
        {
            InitializeComponent();
            this.DataContext = config; // Set the passed config as the DataContext
        }

        private enum MoveDirection { First, Up, Down, Last , Delete}

        private void HandleMoveOperation(object sender, MoveDirection direction)
        {
            if (!(sender is MenuItem menuItem)) return;

            bool isFont = menuItem.Tag != null;
            IList list;
            DataGrid dataGrid;
            int selectedIndex;

            if (isFont)
            {
                list = CurrentConfig.font;
                dataGrid = dataGridFont;
                selectedIndex = dataGridFont.SelectedIndex;
            }
            else
            {
                list = CurrentConfig.page;
                dataGrid = dataGridPage;
                selectedIndex = dataGridPage.SelectedIndex;
            }

            if (selectedIndex < 0 || selectedIndex >= list.Count) return;
            if (direction == MoveDirection.Delete)
            {
                list.RemoveAt(selectedIndex);
                dataGrid.Items.Refresh();

                int newSelectedIndex = Math.Min(selectedIndex, list.Count - 1);
                if (newSelectedIndex >= 0)
                {
                    dataGrid.SelectedIndex = newSelectedIndex;
                }
                return;
            }

            var item = list[selectedIndex];
            int targetIndex = GetTargetIndex(direction, selectedIndex, list.Count);

            if (MoveItemToPosition(list, item, targetIndex))
            {
                dataGrid.Items.Refresh();
                dataGrid.SelectedIndex = targetIndex;
            }
        }

        private int GetTargetIndex(MoveDirection direction, int currentIndex, int count)
        {
            switch (direction)
            {
                case MoveDirection.First: return 0;
                case MoveDirection.Up: return Math.Max(0, currentIndex - 1);
                case MoveDirection.Down: return Math.Min(count - 1, currentIndex + 1);
                case MoveDirection.Last: return count - 1;
                default: return currentIndex;
            }
        }

        // Các phương thức xử lý sự kiện giữ nguyên
        private void MoveUp_Click(object sender, RoutedEventArgs e) => HandleMoveOperation(sender, MoveDirection.Up);
        private void MoveDown_Click(object sender, RoutedEventArgs e) => HandleMoveOperation(sender, MoveDirection.Down);
        private void MoveFirst_Click(object sender, RoutedEventArgs e) => HandleMoveOperation(sender, MoveDirection.First);
        private void MoveLast_Click(object sender, RoutedEventArgs e) => HandleMoveOperation(sender, MoveDirection.Last);
        private void DeleteItem_Click(object sender, RoutedEventArgs e) => HandleMoveOperation(sender, MoveDirection.Delete);

        private bool MoveItemToPosition(IList list, object itemToMove, int targetIndex)
        {
            if (list == null || itemToMove == null) return false;

            int currentIndex = list.IndexOf(itemToMove);
            if (currentIndex < 0 || targetIndex < 0 || targetIndex >= list.Count) return false;
            if (currentIndex == targetIndex) return false;

            list.RemoveAt(currentIndex);
            list.Insert(targetIndex, itemToMove);
            return true;
        }

        private void configLocationButton_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new System.Windows.Forms.FolderBrowserDialog();
            if (dlg.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
                string folderLocation = dlg.SelectedPath;
                Properties.Settings.Default.configLocation = folderLocation;
            }
        }
        private void btnOk_Click(object sender, RoutedEventArgs e)
        {
            Properties.Settings.Default.Save();
            this.DialogResult = true;
            this.Close();
        }

        private void btnCancel_Click(object sender, RoutedEventArgs e)
        {
            this.DialogResult = false;
            this.Close();
        }

        private void btnConfigSave_Click(object sender, RoutedEventArgs e)
        {
            Properties.Settings.Default.Save();
        }
    }
    public class PaperSizeItemsSource
    {
        public static Array GetPaperSizes()
        {
            return Enum.GetValues(typeof(WdPaperSize));
        }

        public static string[] GetPaperSizeDisplayNames()
        {
            var converter = new PaperSizeConverter();
            var paperSizes = Enum.GetValues(typeof(WdPaperSize));
            var displayNames = new List<string>();

            foreach (WdPaperSize paperSize in paperSizes)
            {
                displayNames.Add(converter.Convert(paperSize, typeof(string), null, CultureInfo.CurrentCulture) as string);
            }

            return displayNames.ToArray();
        }
    }
    public class PaperSizeConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is WdPaperSize paperSize)
            {
                return GetDisplayName(paperSize);
            }
            return value?.ToString() ?? string.Empty;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is string stringValue)
            {
                return GetPaperSizeFromDisplayName(stringValue);
            }
            return value;
        }

        private string GetDisplayName(WdPaperSize paperSize)
        {
            switch (paperSize)
            {
                case WdPaperSize.wdPaper10x14: return "10x14 inches";
                case WdPaperSize.wdPaper11x17: return "11x17 inches";
                case WdPaperSize.wdPaperA3: return "A3";
                case WdPaperSize.wdPaperA4: return "A4";
                case WdPaperSize.wdPaperA4Small: return "A4 Small";
                case WdPaperSize.wdPaperA5: return "A5";
                case WdPaperSize.wdPaperB4: return "B4";
                case WdPaperSize.wdPaperB5: return "B5";
                case WdPaperSize.wdPaperCSheet: return "C Sheet";
                case WdPaperSize.wdPaperCustom: return "Custom";
                case WdPaperSize.wdPaperDSheet: return "D Sheet";
                case WdPaperSize.wdPaperEnvelope10: return "Envelope #10";
                case WdPaperSize.wdPaperEnvelope11: return "Envelope #11";
                case WdPaperSize.wdPaperEnvelope12: return "Envelope #12";
                case WdPaperSize.wdPaperEnvelope14: return "Envelope #14";
                case WdPaperSize.wdPaperEnvelope9: return "Envelope #9";
                case WdPaperSize.wdPaperEnvelopeB4: return "Envelope B4";
                case WdPaperSize.wdPaperEnvelopeB5: return "Envelope B5";
                case WdPaperSize.wdPaperEnvelopeB6: return "Envelope B6";
                case WdPaperSize.wdPaperEnvelopeC3: return "Envelope C3";
                case WdPaperSize.wdPaperEnvelopeC4: return "Envelope C4";
                case WdPaperSize.wdPaperEnvelopeC5: return "Envelope C5";
                case WdPaperSize.wdPaperEnvelopeC6: return "Envelope C6";
                case WdPaperSize.wdPaperEnvelopeC65: return "Envelope C65";
                case WdPaperSize.wdPaperEnvelopeDL: return "Envelope DL";
                case WdPaperSize.wdPaperEnvelopeItaly: return "Envelope Italy";
                case WdPaperSize.wdPaperEnvelopeMonarch: return "Envelope Monarch";
                case WdPaperSize.wdPaperEnvelopePersonal: return "Envelope Personal";
                case WdPaperSize.wdPaperESheet: return "E Sheet";
                case WdPaperSize.wdPaperExecutive: return "Executive";
                case WdPaperSize.wdPaperFanfoldLegalGerman: return "Fanfold Legal German";
                case WdPaperSize.wdPaperFanfoldStdGerman: return "Fanfold Std German";
                case WdPaperSize.wdPaperFanfoldUS: return "Fanfold US";
                case WdPaperSize.wdPaperFolio: return "Folio";
                case WdPaperSize.wdPaperLedger: return "Ledger";
                case WdPaperSize.wdPaperLegal: return "Legal";
                case WdPaperSize.wdPaperLetter: return "Letter";
                case WdPaperSize.wdPaperLetterSmall: return "Letter Small";
                case WdPaperSize.wdPaperNote: return "Note";
                case WdPaperSize.wdPaperQuarto: return "Quarto";
                case WdPaperSize.wdPaperStatement: return "Statement";
                case WdPaperSize.wdPaperTabloid: return "Tabloid";
                default: return paperSize.ToString();
            }
        }

        private WdPaperSize GetPaperSizeFromDisplayName(string displayName)
        {
            // Tạo dictionary để ánh xạ ngược
            var mapping = new Dictionary<string, WdPaperSize>
        {
            {"10x14 inches", WdPaperSize.wdPaper10x14},
            {"11x17 inches", WdPaperSize.wdPaper11x17},
            {"A3", WdPaperSize.wdPaperA3},
            {"A4", WdPaperSize.wdPaperA4},
            {"A4 Small", WdPaperSize.wdPaperA4Small},
            {"A5", WdPaperSize.wdPaperA5},
            {"B4", WdPaperSize.wdPaperB4},
            {"B5", WdPaperSize.wdPaperB5},
            {"C Sheet", WdPaperSize.wdPaperCSheet},
            {"Custom", WdPaperSize.wdPaperCustom},
            {"D Sheet", WdPaperSize.wdPaperDSheet},
            {"Envelope #10", WdPaperSize.wdPaperEnvelope10},
            {"Envelope #11", WdPaperSize.wdPaperEnvelope11},
            {"Envelope #12", WdPaperSize.wdPaperEnvelope12},
            {"Envelope #14", WdPaperSize.wdPaperEnvelope14},
            {"Envelope #9", WdPaperSize.wdPaperEnvelope9},
            {"Envelope B4", WdPaperSize.wdPaperEnvelopeB4},
            {"Envelope B5", WdPaperSize.wdPaperEnvelopeB5},
            {"Envelope B6", WdPaperSize.wdPaperEnvelopeB6},
            {"Envelope C3", WdPaperSize.wdPaperEnvelopeC3},
            {"Envelope C4", WdPaperSize.wdPaperEnvelopeC4},
            {"Envelope C5", WdPaperSize.wdPaperEnvelopeC5},
            {"Envelope C6", WdPaperSize.wdPaperEnvelopeC6},
            {"Envelope C65", WdPaperSize.wdPaperEnvelopeC65},
            {"Envelope DL", WdPaperSize.wdPaperEnvelopeDL},
            {"Envelope Italy", WdPaperSize.wdPaperEnvelopeItaly},
            {"Envelope Monarch", WdPaperSize.wdPaperEnvelopeMonarch},
            {"Envelope Personal", WdPaperSize.wdPaperEnvelopePersonal},
            {"E Sheet", WdPaperSize.wdPaperESheet},
            {"Executive", WdPaperSize.wdPaperExecutive},
            {"Fanfold Legal German", WdPaperSize.wdPaperFanfoldLegalGerman},
            {"Fanfold Std German", WdPaperSize.wdPaperFanfoldStdGerman},
            {"Fanfold US", WdPaperSize.wdPaperFanfoldUS},
            {"Folio", WdPaperSize.wdPaperFolio},
            {"Ledger", WdPaperSize.wdPaperLedger},
            {"Legal", WdPaperSize.wdPaperLegal},
            {"Letter", WdPaperSize.wdPaperLetter},
            {"Letter Small", WdPaperSize.wdPaperLetterSmall},
            {"Note", WdPaperSize.wdPaperNote},
            {"Quarto", WdPaperSize.wdPaperQuarto},
            {"Statement", WdPaperSize.wdPaperStatement},
            {"Tabloid", WdPaperSize.wdPaperTabloid}
        };

            return mapping.TryGetValue(displayName, out var paperSize) ? paperSize : WdPaperSize.wdPaperA4;
        }
    }
}