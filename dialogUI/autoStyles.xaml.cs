using Microsoft.Office.Interop.Word;
using Newtonsoft.Json; // Sử dụng Newtonsoft.Json
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel; // Sử dụng ObservableCollection
using System.ComponentModel; // Sử dụng INotifyPropertyChanged
using System.Linq;
using System.Runtime.CompilerServices; // Sử dụng CallerMemberName
using System.Windows;
//using System.Windows.Documents;

namespace TextAutomation
{
    public partial class autoStyles : System.Windows.Window, INotifyPropertyChanged // Implement INotifyPropertyChanged
    {
        

        public string jsonPath = ConfigHelper.GetConfigPath("styles.json");

        // Sử dụng ObservableCollection để UI tự cập nhật khi thêm/xóa style
        private ObservableCollection<userStyle> _stylesCollection = new ObservableCollection<userStyle>();
        public ObservableCollection<userStyle> StylesCollection
        {
            get => _stylesCollection;
            set => SetField(ref _stylesCollection, value);
        }

        private userStyle _selectedUserStyle;
        public userStyle SelectedUserStyle
        {
            get => _selectedUserStyle;
            set
            {
                if (SetField(ref _selectedUserStyle, value) && value != null)
                {
                    // Khi style được chọn, tạo hoặc cập nhật đối tượng ViewModel cho TabControl
                    SelectedUserStyleData = new StyleViewModel(value);
                    // Thông báo rằng DataContext cho TabControl đã thay đổi
                    OnPropertyChanged(nameof(SelectedUserStyleData));
                }
                else if (value == null)
                {
                    // Nếu không có gì được chọn (ví dụ sau khi xóa), xóa ViewModel
                    SelectedUserStyleData = null;
                    OnPropertyChanged(nameof(SelectedUserStyleData));
                }
            }
        }

        // ViewModel riêng để chứa dữ liệu cho style đang được chọn trên UI
        // Điều này giúp tách biệt dữ liệu đang chỉnh sửa khỏi dữ liệu gốc trong StylesCollection
        // cho đến khi người dùng nhấn Save hoặc Apply.
        private StyleViewModel _selectedUserStyleData;
        public StyleViewModel SelectedUserStyleData
        {
            get => _selectedUserStyleData;
            set => SetField(ref _selectedUserStyleData, value);
        }

        
        public autoStyles(Paragraph paragraph = null)
        {
            InitializeComponent();
            DataContext = this; // Đặt DataContext là chính nó  
            var loadedStyles = StyleIOManager.LoadStyles(jsonPath);
            if (paragraph != null)
            {
                userStyle newStyle = StyleIOManager.CreateUserStylesFromParagraph(paragraph);
                loadedStyles.Add(newStyle);

                // Save newStyle to D:\newstyle_debug.json for debugging  
                try
                {
                    string debugJsonPath = @"D:\newstyle_debug.json";
                    string newStyleJson = JsonConvert.SerializeObject(newStyle, Formatting.Indented);
                    System.IO.File.WriteAllText(debugJsonPath, newStyleJson);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Failed to save newStyle to debug file.\n{ex.Message}", "Debug Save Error", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
            StylesCollection = new ObservableCollection<userStyle>(loadedStyles);

            // Chọn style đầu tiên nếu có  
            if (StylesCollection.Any())
            {
                SelectedUserStyle = StylesCollection.Last();
                //cbFlows.SelectedIndex = 0;  
                // SelectedUserStyle sẽ được tự động cập nhật qua binding  
            }
            else
            {
                // Nếu không có style nào, có thể hiển thị trạng thái trống hoặc disable các tab  
                SelectedUserStyleData = null;
            }
        }

        // Hàm Load không đổi nhiều, chỉ thay đổi cách deserialize và gán vào ObservableCollection
        
        // --- Event Handlers cho các nút ---
        public void AddStyleFromParagraph(Paragraph paragraph)
        {
            var newStyle = new userStyle();
            newStyle.CreateStyleFromSelected(paragraph);
            StylesCollection.Add(newStyle);
            SelectedUserStyle = newStyle;
        }
        private void Add_Click(object sender, RoutedEventArgs e)
        {
            // Tạo một style mới dựa trên style "Normal" hoặc style mặc định đầu tiên
            var baseStyle = StylesCollection.FirstOrDefault(s => s.NameLocal == "Normal") ?? StylesCollection.FirstOrDefault() ?? StyleIOManager.CreateDefaultUserStyles().userstyles.First();

            var newStyle = new userStyle
            {
                NameLocal = "New Style " + (StylesCollection.Count + 1),
                // Sao chép sâu các thuộc tính nếu cần, hoặc chỉ đặt giá trị cơ bản
                styleProperties = new Dictionary<string, object>(baseStyle.styleProperties), // Shallow copy ok cho dict này?
                fontProperties = new Dictionary<string, object>(baseStyle.fontProperties),
                paragraphProperties = new Dictionary<string, object>(baseStyle.paragraphProperties),
                IsTabstopPosition = baseStyle.IsTabstopPosition,
                tabstops = new ObservableCollection<tabstop>(baseStyle.tabstops.Select(t => new tabstop { Position = t.Position, Alignment = t.Alignment, Leader = t.Leader })), // Deep copy tabstops
                tabstopsAuto = new tabstopsAuto { Columns = baseStyle.tabstopsAuto.Columns, MarginLeft = baseStyle.tabstopsAuto.MarginLeft, FirstTab = baseStyle.tabstopsAuto.FirstTab, LastTab = baseStyle.tabstopsAuto.LastTab } // Deep copy auto tabs
            };
            // Đảm bảo NameLocal là duy nhất nếu cần
            // Cập nhật NameLocal trong dictionary nếu nó vẫn còn ở đó
            newStyle.styleProperties["NameLocal"] = newStyle.NameLocal;


            StylesCollection.Add(newStyle);
            SelectedUserStyle = newStyle; // Chọn style mới được thêm
            MessageBox.Show($"Style '{newStyle.NameLocal}' added.", "Add Style", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void Duplicate_Click(object sender, RoutedEventArgs e)
        {
            if (SelectedUserStyle == null)
            {
                MessageBox.Show("Please select a style to duplicate.", "Duplicate Style", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            try
            {
                // Sử dụng Serialize/Deserialize để tạo bản sao sâu (deep copy)
                string styleJson = JsonConvert.SerializeObject(SelectedUserStyle, StyleIOManager._jsonSettings);
                var duplicatedStyle = JsonConvert.DeserializeObject<userStyle>(styleJson, StyleIOManager._jsonSettings);

                // Đổi tên style mới
                duplicatedStyle.NameLocal = SelectedUserStyle.NameLocal + " Copy";
                // Cập nhật NameLocal trong dictionary nếu có
                if (duplicatedStyle.styleProperties.ContainsKey("NameLocal"))
                {
                    duplicatedStyle.styleProperties["NameLocal"] = duplicatedStyle.NameLocal;
                }
                else
                {
                    // Hoặc thêm vào nếu chưa có (dù không nên xảy ra nếu NameLocal hoạt động đúng)
                    duplicatedStyle.styleProperties.Add("NameLocal", duplicatedStyle.NameLocal);
                }


                StylesCollection.Add(duplicatedStyle);
                SelectedUserStyle = duplicatedStyle; // Chọn style mới
                MessageBox.Show($"Style '{SelectedUserStyle.NameLocal}' duplicated as '{duplicatedStyle.NameLocal}'.", "Duplicate Style", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error duplicating style.\n{ex.Message}", "Duplicate Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void Delete_Click(object sender, RoutedEventArgs e)
        {
            if (SelectedUserStyle == null)
            {
                MessageBox.Show("Please select a style to delete.", "Delete Style", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (MessageBox.Show($"Are you sure you want to delete the style '{SelectedUserStyle.NameLocal}'?",
                                "Confirm Delete", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
            {
                string deletedStyleName = SelectedUserStyle.NameLocal;
                StylesCollection.Remove(SelectedUserStyle);
                // SelectedUserStyle sẽ tự động trở thành null hoặc style trước đó nếu có binding phù hợp,
                // hoặc chúng ta có thể chọn cái đầu tiên nếu còn
                SelectedUserStyle = StylesCollection.FirstOrDefault();
                MessageBox.Show($"Style '{deletedStyleName}' deleted.", "Delete Style", MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }

        // Save chỉ lưu file JSON, không cần cập nhật UI vì Apply đã làm việc đó
        private void Save_Click(object sender, RoutedEventArgs e)
        {
            if (ApplyChangesToSelectedStyle()) // Đảm bảo dữ liệu hiện tại được áp dụng
            {
                try
                {
                    // Gọi phương thức tĩnh để lưu
                    StyleIOManager.SaveStyles(jsonPath, StylesCollection);
                    MessageBox.Show("Styles saved successfully.", "Save Styles", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                catch (Exception ex)
                {
                    // Đã có MessageBox trong SaveStyles, hoặc xử lý thêm ở đây
                    System.Diagnostics.Debug.WriteLine($"Save Error caught in MainWindow: {ex.Message}");
                }
            }
        }

        // Apply cập nhật SelectedUserStyle từ SelectedUserStyleData (ViewModel)
        private void Apply_Click(object sender, RoutedEventArgs e)
        {
            if (ApplyChangesToSelectedStyle())
            {
                MessageBox.Show($"Changes applied to style '{SelectedUserStyle.NameLocal}'.\nRemember to Save to make changes permanent.", "Apply Changes", MessageBoxButton.OK, MessageBoxImage.Information);
                // Cập nhật lại tên trong ComboBox nếu NameLocal đã thay đổi
                // Cách đơn giản là refresh collection binding, nhưng có thể làm mất vị trí scroll.
                // Cách tốt hơn là tìm item và cập nhật nó, hoặc để ObservableCollection tự xử lý nếu NameLocal là property có Notify.
                var tempSelection = SelectedUserStyle;
                var index = StylesCollection.IndexOf(tempSelection);
                StylesCollection.RemoveAt(index);
                StylesCollection.Insert(index, tempSelection); // Re-insert để trigger update
                SelectedUserStyle = tempSelection;


            }
        }

        // Hàm helper để áp dụng thay đổi từ ViewModel vào Model (userStyle gốc)
        private bool ApplyChangesToSelectedStyle()
        {
            if (SelectedUserStyle == null || SelectedUserStyleData == null)
            {
                MessageBox.Show("No style selected or data loaded to apply.", "Apply Changes", MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }

            try
            {
                //--- Cập nhật Style Properties ---
                SelectedUserStyle.styleProperties.Clear();
                // Lấy NameLocal từ ViewModel trước
                var newNameLocal = SelectedUserStyleData.StylePropertiesView.FirstOrDefault(p => p.name == "NameLocal")?.Value?.ToString();
                if (!string.IsNullOrWhiteSpace(newNameLocal))
                {
                    SelectedUserStyle.NameLocal = newNameLocal; // Cập nhật NameLocal gốc
                }
                else
                {
                    // Nếu NameLocal bị xóa hoặc trống, đặt lại tên mặc định hoặc báo lỗi?
                    // Hiện tại cứ để trống và thêm vào dict bên dưới
                }
                // Thêm các thuộc tính được check vào dictionary
                foreach (var prop in SelectedUserStyleData.StylePropertiesView.Where(p => p.IsChecked))
                {
                    SelectedUserStyle.styleProperties[prop.name] = prop.GetSavableValue();
                }
                // Đảm bảo NameLocal luôn có trong dict (dù đã có property riêng)
                if (!SelectedUserStyle.styleProperties.ContainsKey("NameLocal"))
                {
                    SelectedUserStyle.styleProperties["NameLocal"] = SelectedUserStyle.NameLocal;
                }


                //--- Cập nhật Font Properties ---
                SelectedUserStyle.fontProperties.Clear();
                foreach (var prop in SelectedUserStyleData.FontPropertiesView.Where(p => p.IsChecked))
                {
                    SelectedUserStyle.fontProperties[prop.name] = prop.GetSavableValue();
                }

                //--- Cập nhật Paragraph Properties ---
                SelectedUserStyle.paragraphProperties.Clear();
                foreach (var prop in SelectedUserStyleData.ParagraphPropertiesView.Where(p => p.IsChecked))
                {
                    SelectedUserStyle.paragraphProperties[prop.name] = prop.GetSavableValue();
                }

                //--- Cập nhật TabStops ---
                SelectedUserStyle.IsTabstopPosition = SelectedUserStyleData.IsTabstopPosition;
                // Cập nhật danh sách tabstops (cần đảm bảo ObservableCollection được cập nhật đúng)
                SelectedUserStyle.tabstops = new ObservableCollection<tabstop>(SelectedUserStyleData.TabstopsView);
                // Cập nhật tabstopsAuto
                SelectedUserStyle.tabstopsAuto = new tabstopsAuto // Tạo đối tượng mới để tránh tham chiếu
                {
                    Columns = SelectedUserStyleData.TabstopsAutoData.Columns,
                    MarginLeft = SelectedUserStyleData.TabstopsAutoData.MarginLeft,
                    FirstTab = SelectedUserStyleData.TabstopsAutoData.FirstTab,
                    LastTab = SelectedUserStyleData.TabstopsAutoData.LastTab
                };

                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error applying changes.\n{ex.Message}", "Apply Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return false;
            }
        }


        // Reset tải lại dữ liệu cho style đang chọn từ trạng thái gốc (trong StylesCollection)
        private void Reset_Click(object sender, RoutedEventArgs e)
        {
            if (SelectedUserStyle == null)
            {
                MessageBox.Show("Please select a style to reset.", "Reset Style", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (MessageBox.Show($"Are you sure you want to discard changes for '{SelectedUserStyle.NameLocal}' and reload its saved state?",
                                "Confirm Reset", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
            {
                // Chỉ cần tạo lại ViewModel từ SelectedUserStyle gốc
                SelectedUserStyleData = new StyleViewModel(SelectedUserStyle);
                // Thông báo thay đổi để TabControl cập nhật DataContext
                OnPropertyChanged(nameof(SelectedUserStyleData));
                MessageBox.Show($"Changes for '{SelectedUserStyle.NameLocal}' discarded.", "Reset Style", MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }

        private void Close_Click(object sender, RoutedEventArgs e)
        {
            // Có thể thêm kiểm tra nếu có thay đổi chưa lưu
            this.Close();
        }


        // --- INotifyPropertyChanged Implementation ---
        public event PropertyChangedEventHandler PropertyChanged;

        protected virtual void OnPropertyChanged([CallerMemberName] string propertyName = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }

        protected bool SetField<T>(ref T field, T value, [CallerMemberName] string propertyName = null)
        {
            if (EqualityComparer<T>.Default.Equals(field, value)) return false;
            field = value;
            OnPropertyChanged(propertyName);
            return true;
        }

        private void AddFromSelection_Click(object sender, RoutedEventArgs e)
        {
            Microsoft.Office.Interop.Word.Application oWord = Globals.ThisAddIn.Application;
            Paragraph Selection = oWord.Selection.Range.Paragraphs[1];
            userStyle newStyle = StyleIOManager.CreateUserStylesFromParagraph(Selection);
            newStyle.styleProperties["NameLocal"] = newStyle.NameLocal;
            StylesCollection.Add(newStyle);
            SelectedUserStyle = newStyle; // Chọn style mới được thêm
            //MessageBox.Show($"Style '{newStyle.NameLocal}' added.", "Add Style", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }

    // --- ViewModel cho dữ liệu style đang hiển thị/chỉnh sửa ---
    // --- core/stylesNode.cs ---//
}