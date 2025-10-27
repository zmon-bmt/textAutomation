using Microsoft.Office.Interop.Word;
using Newtonsoft.Json;
using Newtonsoft.Json.Converters;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Windows;

namespace TextAutomation
{
    public class StyleViewModel : INotifyPropertyChanged
    {
        // --- Defaults (Static để không tạo lại mỗi lần) ---
        public static readonly wfType[] DefaultStyleProperties = StyleIOManager.DefaultStyleProperties;
        public static readonly wfType[] DefaultFontProperties = StyleIOManager.DefaultFontProperties;
        public static readonly wfType[] DefaultParagraphProperties = StyleIOManager.DefaultParagraphProperties;


        // --- Properties cho Binding trong các Tab ---
        // Sử dụng ObservableCollection để ListView/DataGrid tự cập nhật
        public ObservableCollection<wfType> StylePropertiesView { get; set; }
        public ObservableCollection<wfType> FontPropertiesView { get; set; }
        public ObservableCollection<wfType> ParagraphPropertiesView { get; set; }

        private bool _isTabstopPosition;
        public bool IsTabstopPosition
        {
            get => _isTabstopPosition;
            set
            {
                if (SetField(ref _isTabstopPosition, value))
                {
                    // Khi thay đổi cái này, cập nhật cái kia và thông báo cả hai
                    OnPropertyChanged(nameof(IsTabstopColumn));
                }
            }
        }

        // Property phụ thuộc cho CheckBox thứ hai
        public bool IsTabstopColumn
        {
            get => !_isTabstopPosition;
            set => IsTabstopPosition = !value; // Setter sẽ tự động gọi OnPropertyChanged cho IsTabstopPosition và IsTabstopColumn
        }


        public ObservableCollection<tabstop> TabstopsView { get; set; }
        public tabstopsAuto TabstopsAutoData { get; set; } // Chỉ cần một đối tượng


        // Constructor nhận userStyle gốc để khởi tạo dữ liệu ViewModel
        public StyleViewModel(userStyle sourceStyle)
        {
            StylePropertiesView = new ObservableCollection<wfType>();
            FontPropertiesView = new ObservableCollection<wfType>();
            ParagraphPropertiesView = new ObservableCollection<wfType>();

            PopulatePropertiesView(StylePropertiesView, DefaultStyleProperties, sourceStyle.styleProperties);
            // Xử lý đặc biệt cho NameLocal để đảm bảo nó luôn có mặt và có thể chỉnh sửa
            var nameLocalProp = StylePropertiesView.FirstOrDefault(p => p.name == "NameLocal");
            if (nameLocalProp == null)
            {
                // Nếu không có trong default, thêm vào (dù nên có)
                nameLocalProp = wfType.CreateWfType(typeof(string), "NameLocal", sourceStyle.NameLocal ?? "Unnamed Style");
                nameLocalProp.IsChecked = true; // Luôn check NameLocal? Hoặc chỉ check nếu có trong dict gốc?
                StylePropertiesView.Insert(0, nameLocalProp); // Thêm vào đầu cho dễ thấy
            }
            else
            {
                // Nếu có trong default nhưng không có trong dict gốc, lấy từ sourceStyle.NameLocal
                if (!sourceStyle.styleProperties.ContainsKey("NameLocal"))
                {
                    nameLocalProp.Value = sourceStyle.NameLocal;
                    // Quyết định xem có nên check không nếu nó không có trong dict gốc
                    // nameLocalProp.IsChecked = false; // Hoặc true nếu muốn luôn lưu NameLocal
                }
                // Nếu NameLocal là rỗng trong dữ liệu gốc, đặt giá trị mặc định
                if (string.IsNullOrWhiteSpace(nameLocalProp.Value?.ToString()))
                {
                    nameLocalProp.Value = sourceStyle.NameLocal; // Lấy từ property NameLocal
                }

            }


            PopulatePropertiesView(FontPropertiesView, DefaultFontProperties, sourceStyle.fontProperties);
            PopulatePropertiesView(ParagraphPropertiesView, DefaultParagraphProperties, sourceStyle.paragraphProperties);

            IsTabstopPosition = sourceStyle.IsTabstopPosition;
            // Tạo bản sao của danh sách tabstops để chỉnh sửa không ảnh hưởng trực tiếp đến gốc
            TabstopsView = new ObservableCollection<tabstop>(sourceStyle.tabstops.Select(t => new tabstop { Position = t.Position, Alignment = t.Alignment, Leader = t.Leader }));
            // Tạo bản sao của tabstopsAuto
            TabstopsAutoData = new tabstopsAuto
            {
                Columns = sourceStyle.tabstopsAuto.Columns,
                MarginLeft = sourceStyle.tabstopsAuto.MarginLeft,
                FirstTab = sourceStyle.tabstopsAuto.FirstTab,
                LastTab = sourceStyle.tabstopsAuto.LastTab
            };

            // Gán lại event handler nếu tabstopsAuto cần thông báo thay đổi (nếu nó triển khai INotifyPropertyChanged)
            // if (TabstopsAutoData is INotifyPropertyChanged npc) npc.PropertyChanged += (s, e) => OnPropertyChanged(nameof(TabstopsAutoData));

        }

        // Hàm helper để điền dữ liệu vào các ObservableCollection cho UI
        private void PopulatePropertiesView(ObservableCollection<wfType> targetView, wfType[] defaults, Dictionary<string, object> sourceProperties)
        {
            targetView.Clear();
            foreach (var defaultProp in defaults)
            {
                var prop = wfType.Clone(defaultProp); // Tạo bản sao từ default

                if (sourceProperties.TryGetValue(prop.name, out object sourceValue))
                {
                    prop.IsChecked = true;
                    // Cố gắng chuyển đổi giá trị từ source (có thể là string/long từ JSON) sang kiểu đích
                    try
                    {
                        prop.SetValueCorrectType(sourceValue);
                    }
                    catch (Exception ex)
                    {
                        // Ghi log hoặc hiển thị cảnh báo nếu chuyển đổi thất bại
                        Console.WriteLine($"Warning: Could not convert value for property '{prop.name}'. Using default. Error: {ex.Message}");
                        prop.IsChecked = false; // Bỏ check nếu không convert được? Hoặc giữ nguyên giá trị gốc?
                        prop.Value = defaultProp.Value; // Reset về default value
                    }
                }
                else
                {
                    prop.IsChecked = false;
                    // Giá trị Value đã được đặt từ defaultProp khi Clone
                }
                targetView.Add(prop);
            }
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
    }


    // --- Data Classes (Cập nhật để sử dụng ObservableCollection và thêm NameLocal) ---

    public class wfType : INotifyPropertyChanged // Thêm INotifyPropertyChanged để binding Value/IsChecked 2 chiều hoạt động tốt hơn
    {
        private object _value;
        public object Value
        {
            get => _value;
            set => SetField(ref _value, value);
        }

        private bool _isChecked = false;
        public bool IsChecked
        {
            get => _isChecked;
            set => SetField(ref _isChecked, value);
        }

        public string name { get; set; } // Giữ nguyên

        private Type _controlType;
        private Array _cachedValue; // Cho ComboBox ItemsSource
        private string _controlName; // Cho ContentControl Trigger

        public Type controlType
        {
            get => _controlType;
            set
            {
                if (_controlType != value) // Chỉ xử lý nếu thay đổi
                {
                    _controlType = value;
                    _cachedValue = null; // Reset cache
                    _controlName = "TextBox"; // Default

                    if (_controlType != null)
                    {
                        if (_controlType.IsEnum)
                        {
                            try
                            {
                                // Lấy danh sách giá trị Enum
                                _cachedValue = Enum.GetValues(_controlType);
                                _controlName = "ComboBox";
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine($"Error getting enum values for {controlType.Name}: {ex.Message}");
                                // Giữ nguyên là TextBox nếu lỗi
                            }

                        }
                        else if (_controlType == typeof(bool))
                        {
                            _controlName = "CheckBox";
                        }
                        else if (_controlType == typeof(float) || _controlType == typeof(int) || _controlType == typeof(double) || _controlType == typeof(decimal))
                        {
                            _controlName = "TextBox"; // Vẫn là TextBox nhưng có thể thêm validation số
                        }
                        else // string, etc.
                        {
                            _controlName = "TextBox";
                        }
                    }
                    // Thông báo thay đổi cho các property phụ thuộc
                    OnPropertyChanged(nameof(controlType));
                    OnPropertyChanged(nameof(controlValue));
                    OnPropertyChanged(nameof(controlEdit));
                }
            }
        }

        // Property cho ItemsSource của ComboBox
        public Array controlValue => _cachedValue;

        // Property cho Trigger của ContentControl
        public string controlEdit => _controlName ?? "TextBox";


        // Hàm helper để tạo wfType mới (ít dùng hơn Clone)
        public static wfType CreateWfType(Type type, string name, object initialValue, bool isChecked = false)
        {
            var wf = new wfType { name = name, IsChecked = isChecked };
            wf.controlType = type; // Setter sẽ tính toán controlEdit và controlValue
            wf.SetValueCorrectType(initialValue); // Gán giá trị ban đầu đúng kiểu
            return wf;
        }

        // Hàm helper để Clone wfType (quan trọng khi tạo View từ Default)
        public static wfType Clone(wfType source)
        {
            var clone = new wfType
            {
                name = source.name,
                _controlType = source._controlType, // Sao chép trực tiếp để không trigger setter lần nữa
                _cachedValue = source._cachedValue,
                _controlName = source._controlName,
                IsChecked = source.IsChecked, // Sao chép trạng thái check
                                              // Value cần được sao chép cẩn thận, đặc biệt với kiểu tham chiếu
                                              // Hiện tại chỉ sao chép nông, đủ dùng cho kiểu giá trị và Enum
                Value = source.Value
            };
            return clone;
        }

        // Hàm cố gắng đặt giá trị và chuyển đổi kiểu nếu cần
        public void SetValueCorrectType(object sourceValue)
        {
            if (sourceValue == null)
            {
                Value = null; // Hoặc giá trị mặc định của kiểu?
                return;
            }

            if (_controlType == null)
            {
                Value = sourceValue; // Không biết kiểu đích, gán trực tiếp
                return;
            }

            try
            {
                // Xử lý Enum đặc biệt: JSON có thể trả về string hoặc long/int
                if (_controlType.IsEnum)
                {
                    if (sourceValue is string enumString)
                    {
                        Value = Enum.Parse(_controlType, enumString, true); // true = ignore case
                    }
                    else // Thử chuyển từ kiểu số (long/int)
                    {
                        Value = Enum.ToObject(_controlType, sourceValue);
                    }
                }
                // Xử lý Boolean: JSON thường trả về bool, không cần làm gì nhiều
                else if (_controlType == typeof(bool))
                {
                    Value = Convert.ChangeType(sourceValue, _controlType);
                }
                // Xử lý Số (float): JSON có thể trả về double hoặc long
                else if (_controlType == typeof(float))
                {
                    // Cần CultureInfo để xử lý dấu thập phân '.' hoặc ','
                    Value = Convert.ToSingle(sourceValue, CultureInfo.InvariantCulture);
                }
                // Xử lý Số (int)
                else if (_controlType == typeof(int))
                {
                    Value = Convert.ToInt32(sourceValue);
                }
                // Các kiểu khác (string, etc.)
                else
                {
                    Value = Convert.ChangeType(sourceValue, _controlType);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error in SetValueCorrectType for '{name}' with value '{sourceValue}' to type '{_controlType.Name}': {ex.Message}");
                // Ném lại lỗi để lớp gọi xử lý hoặc gán giá trị mặc định
                throw; // Hoặc: Value = GetDefaultValue(_controlType);
            }
        }

        // Lấy giá trị để lưu vào JSON (ví dụ: Enum thành string)
        public object GetSavableValue()
        {
            if (Value != null && _controlType != null && _controlType.IsEnum)
            {
                return Value.ToString(); // Lưu Enum dưới dạng chuỗi
            }
            // Trả về giá trị gốc cho các kiểu khác
            return Value;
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
    }


    // Class tabstop không cần thay đổi nhiều, nhưng nên triển khai INotifyPropertyChanged nếu muốn sửa trực tiếp trong DataGrid phản ánh ngay lập tức (dù thường không cần)
    public class tabstop //: INotifyPropertyChanged // Có thể thêm nếu cần
    {
        public float Position { get; set; }
        public WdTabAlignment Alignment { get; set; }
        public WdTabLeader Leader { get; set; }

        // Thêm INotifyPropertyChanged nếu cần thiết
    }

    // Class này cũng có thể triển khai INotifyPropertyChanged nếu các TextBox cần cập nhật 2 chiều ngay lập tức
    public class tabstopsAuto // : INotifyPropertyChanged // Có thể thêm nếu cần
    {
        public int Columns { get; set; }
        public float MarginLeft { get; set; }
        public bool FirstTab { get; set; }
        public bool LastTab { get; set; }
        // Thêm INotifyPropertyChanged nếu cần thiết
    }

    // Cập nhật userStyle để có NameLocal và sử dụng ObservableCollection
    public class userStyle : INotifyPropertyChanged
    {
        private string _nameLocal = "Default Style";
        // Property chính để hiển thị và quản lý tên style
        // JsonProperty để đảm bảo nó được serialize/deserialize đúng cách
        [JsonProperty("NameLocal")]
        public string NameLocal
        {
            get => _nameLocal;
            set
            {
                if (SetField(ref _nameLocal, value))
                {
                    // Đồng bộ giá trị vào dictionary nếu cần (tuỳ chiến lược)
                    // styleProperties["NameLocal"] = value;
                    // OnPropertyChanged(nameof(styleProperties)); // Thông báo nếu dict thay đổi
                }
            }
        }

        public Dictionary<string, object> styleProperties { get; set; } = new Dictionary<string, object>();
        public Dictionary<string, object> fontProperties { get; set; } = new Dictionary<string, object>();
        public Dictionary<string, object> paragraphProperties { get; set; } = new Dictionary<string, object>();

        // Sử dụng Property thay vì Field để binding hoạt động tốt hơn
        private bool _isTabstopPosition = true;
        public bool IsTabstopPosition
        {
            get => _isTabstopPosition;
            set => SetField(ref _isTabstopPosition, value);
            // Không cần IsTabstopColumn ở đây, chỉ cần trong ViewModel
        }


        // Sử dụng ObservableCollection cho tabstops
        public ObservableCollection<tabstop> tabstops { get; set; } = new ObservableCollection<tabstop>();

        public tabstopsAuto tabstopsAuto { get; set; } = new tabstopsAuto();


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
        public void CreateStyleFromSelected(Paragraph paragraph)
        {
            if (paragraph == null)
            {
                MessageBox.Show("No paragraph selected.", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            try
            {
                // Create a new userStyle object  // Extract style properties  
                Microsoft.Office.Interop.Word.Style style = (Microsoft.Office.Interop.Word.Style)paragraph.Range.get_Style();
                if (style == null)
                {
                    NameLocal = "Default Style";
                    foreach (var property in StyleIOManager.DefaultStyleProperties)
                    {
                        styleProperties[property.name] = property.Value;
                    }
                }
                else
                {
                    NameLocal = style.NameLocal;
                    styleProperties["QuickStyle"] = style.QuickStyle;
                    styleProperties["Description"] = style.Description;
                    styleProperties["LanguageID"] = style.LanguageID;
                    styleProperties["BaseStyle"] = style.get_BaseStyle();
                    styleProperties["type"] = style.Type;
                    styleProperties["AutomaticallyUpdate"] = style.AutomaticallyUpdate;
                }

                // Extract font properties  
                var font = paragraph.Range.Font;
                fontProperties["Bold"] = font.Bold == 1;
                fontProperties["Italic"] = font.Italic == 1;
                fontProperties["Size"] = font.Size;
                fontProperties["ColorIndex"] = font.ColorIndex;
                fontProperties["Underline"] = font.Underline;

                // Extract paragraph properties  
                paragraphProperties["Alignment"] = paragraph.Alignment;
                paragraphProperties["LeftIndent"] = paragraph.LeftIndent;
                paragraphProperties["RightIndent"] = paragraph.RightIndent;
                paragraphProperties["SpaceBefore"] = paragraph.SpaceBefore;
                paragraphProperties["SpaceAfter"] = paragraph.SpaceAfter;
                paragraphProperties["LineSpacing"] = paragraph.LineSpacing;

                // Add tabstops if any  
                foreach (TabStop tab in paragraph.TabStops)
                {
                    tabstops.Add(new tabstop
                    {
                        Position = tab.Position,
                        Alignment = tab.Alignment,
                        Leader = tab.Leader
                    });
                }
                MessageBox.Show("Style created successfully from the selected paragraph.", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error creating style: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }

    // userStyles không cần thay đổi nhiều
    public class userStyles
    {
        // Đổi tên thành UserStyles cho đúng chuẩn C# naming convention (tùy chọn)
        public List<userStyle> userstyles { get; set; } = new List<userStyle>();
        
    }

    // EnumValues không thay đổi
    public static class EnumValues
    {
        public static Array _wdTabAlignmentValues => Enum.GetValues(typeof(WdTabAlignment));
        public static Array _wdTabLeaderValues => Enum.GetValues(typeof(WdTabLeader));
        public static Array _wdColorIndex => Enum.GetValues(typeof(WdColorIndex));
        public static Array _wdUnderline => Enum.GetValues(typeof(WdUnderline));
        public static Array _wdColor => Enum.GetValues(typeof(WdColor));
        public static Array _wdLineSpacing => Enum.GetValues(typeof(WdLineSpacing));
        public static Array _wdParagraphAlignment => Enum.GetValues(typeof(WdParagraphAlignment));
        public static Array _wdOutlineLevel => Enum.GetValues(typeof(WdOutlineLevel));
        public static Array _wdLanguageID => Enum.GetValues(typeof(WdLanguageID));
        public static Array _wdStyleType => Enum.GetValues(typeof(WdStyleType));
        // Thêm các Enum khác nếu cần
    }
    public class SelectableStyleViewModel : INotifyPropertyChanged
    {
        private bool _isSelected;
        public userStyle OriginalStyle { get; } // Giữ tham chiếu đến style gốc

        public bool IsSelected
        {
            get => _isSelected;
            set => SetField(ref _isSelected, value);
        }

        // Các thuộc tính chỉ đọc để binding vào ListView
        public string NameLocal => OriginalStyle?.NameLocal ?? "N/A";
        public string Description
        {
            get
            {
                if (OriginalStyle?.styleProperties != null &&
                    OriginalStyle.styleProperties.TryGetValue("Description", out object descObj))
                {
                    return descObj?.ToString() ?? string.Empty;
                }
                return string.Empty;
            }
        }


        public SelectableStyleViewModel(userStyle original)
        {
            OriginalStyle = original;
            _isSelected = false; // Mặc định không chọn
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
    }
    public static class StyleIOManager
    {
        // Chuyển JsonSerializerSettings vào đây
        public static readonly JsonSerializerSettings _jsonSettings = new JsonSerializerSettings
        {
            Converters = new List<JsonConverter> { new StringEnumConverter() },
            Formatting = Formatting.Indented
        };

        // Hàm Load chính - Giờ trả về List<userStyle>
        public static List<userStyle> LoadStyles(string jsonPath)
        {
            userStyles loadedData = null;
            if (File.Exists(jsonPath))
            {
                try
                {
                    loadedData = JsonConvert.DeserializeObject<userStyles>(File.ReadAllText(jsonPath), _jsonSettings);
                }
                catch (Exception ex)
                {
                    // Có thể bỏ MessageBox ở đây và để lớp gọi xử lý lỗi
                    // Hoặc giữ lại nếu muốn thông báo ngay lập tức
                    MessageBox.Show($"Error loading styles.json. Default styles will be created if possible.\n{ex.Message}", "Load Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            }

            // Nếu load lỗi hoặc file không tồn tại
            if (loadedData == null || loadedData.userstyles == null)
            {
                loadedData = CreateDefaultUserStyles(); // loadedData là userStyles
                try
                {
                    if (!File.Exists(jsonPath) || string.IsNullOrWhiteSpace(File.ReadAllText(jsonPath)))
                    {
                        // Sửa lại ở đây: Truyền vào loadedData.userstyles
                        StyleIOManager.SaveStyles(jsonPath, loadedData.userstyles);
                        MessageBox.Show($"Default styles.json created at: {jsonPath}", "Default Styles Created", MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Error saving default styles.json.\n{ex.Message}", "Save Error", MessageBoxButton.OK);
                    return new List<userStyle>();
                }
            }

            return loadedData.userstyles ?? new List<userStyle>();
        }

        // Hàm Save - giờ nhận List<userStyle>
        public static void SaveStyles(string jsonPath, IEnumerable<userStyle> stylesToSave)
        {
            if (stylesToSave == null) return;

            try
            {
                var dataToSave = new userStyles { userstyles = stylesToSave.ToList() };
                string jsonOutput = JsonConvert.SerializeObject(dataToSave, _jsonSettings);
                File.WriteAllText(jsonPath, jsonOutput);
            }
            catch (Exception ex)
            {
                // Ném lại lỗi hoặc hiển thị thông báo
                MessageBox.Show($"Error saving styles to {jsonPath}\n{ex.Message}", "Save Error", MessageBoxButton.OK, MessageBoxImage.Error);
                // throw; // Ném lại để lớp gọi biết có lỗi
            }
        }

        // Hàm tạo dữ liệu mặc định (giữ nguyên logic)
        public static userStyles CreateDefaultUserStyles()
        {
            // Copy logic tạo userStyles mặc định từ MainWindow vào đây
            // Đảm bảo các Enum của Word (WdLanguageID, etc.) có thể truy cập
            return new userStyles()
            {
                userstyles = new List<userStyle>()
                {
                    new userStyle()
                    {
                        NameLocal = "Default Style",
                        styleProperties = new Dictionary<string, object>() { /* ... */ },
                        fontProperties = new Dictionary<string, object>() { /* ... */ },
                        paragraphProperties = new Dictionary<string, object>() { /* ... */ },
                        IsTabstopPosition = true,
                        tabstops = new ObservableCollection<tabstop>(),
                        tabstopsAuto = new tabstopsAuto()
                    }
                    // Thêm các style mặc định khác nếu cần
                }
            };
        }
        public static userStyle CreateUserStylesFromParagraph(Paragraph paragraph)
        {
            if (paragraph == null) return null;
            if (paragraph.get_Style() == null) return null;
            try
            {
                Microsoft.Office.Interop.Word.Style currentStyle = (Microsoft.Office.Interop.Word.Style)paragraph.get_Style();
                if (currentStyle.NameLocal=="Normal")
                {
                    Dictionary<string, object> styleProperties = DefaultStyleProperties.ToDictionary(prop => prop.name, prop => prop.Value);
                    Dictionary<string, object> fontProperties = DefaultFontProperties.ToDictionary(prop => prop.name, prop =>
                    {
                        var fontProperty = typeof(Font).GetProperty(prop.name);
                        return fontProperty != null ? fontProperty.GetValue(paragraph.Range.Font) : prop.Value;
                    });
                    Dictionary<string, object> paragraphProperties = DefaultParagraphProperties.ToDictionary(prop => prop.name, prop =>
                    {
                        var paragraphProperty = typeof(Paragraph).GetProperty(prop.name);
                        return paragraphProperty != null ? paragraphProperty.GetValue(paragraph) : prop.Value;
                    });
                    return new userStyle()
                    {
                        NameLocal = "New Style from Paragraph",
                        styleProperties = styleProperties,
                        fontProperties = fontProperties,
                        paragraphProperties = paragraphProperties,
                        IsTabstopPosition = true,
                        tabstops = new ObservableCollection<tabstop>(),
                        tabstopsAuto = new tabstopsAuto()
                    };
                }
                else
                {
                    Microsoft.Office.Interop.Word.Style baseStyle = (Microsoft.Office.Interop.Word.Style)currentStyle.get_BaseStyle();
                    Microsoft.Office.Interop.Word.Font baseFont = baseStyle.Font;
                    Microsoft.Office.Interop.Word.ParagraphFormat baseParagraphFormat = baseStyle.ParagraphFormat;

                    Dictionary<string, object> styleProperties = new Dictionary<string, object>
                    {
                       { "QuickStyle", false },
                       { "Description", currentStyle.Description },
                       { "LanguageID", currentStyle.LanguageID },
                       { "BaseStyle", currentStyle.NameLocal},
                       { "type", currentStyle.Type },
                       { "AutomaticallyUpdate", false }
                    };
                    var fontProperties = GetModifiedProperties(
                        paragraph.Range.Font,
                        baseFont,
                        DefaultFontProperties
                    );

                    // Lọc paragraph properties
                    var paragraphProperties = GetModifiedProperties(
                        paragraph.Range.ParagraphFormat,
                        baseParagraphFormat,
                        DefaultParagraphProperties
                    );
                    return new userStyle()
                    {
                        NameLocal = "New Style from Paragraph",
                        styleProperties = styleProperties,
                        fontProperties = fontProperties,
                        paragraphProperties = paragraphProperties,
                        IsTabstopPosition = true,
                        tabstops = new ObservableCollection<tabstop>(),
                        tabstopsAuto = new tabstopsAuto()
                    };
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error creating userStyle from paragraph: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            return CreateDefaultUserStyles().userstyles[0];
        }

        // Các hằng số Default...Properties có thể giữ ở MainWindow hoặc chuyển vào đây nếu tiện
        // public static readonly wfType[] DefaultStyleProperties = ...
        public static readonly wfType[] DefaultFontProperties =
        {
            new wfType { name = "AllCaps", Value = false, controlType = typeof(bool) },
            new wfType { name = "Bold", Value = false, controlType = typeof(bool) },
            new wfType { name = "ColorIndex", Value = WdColorIndex.wdRed, controlType = typeof(WdColorIndex) },
            new wfType { name = "Hidden", Value = false, controlType = typeof(bool) },
            new wfType { name = "Italic", Value = false, controlType = typeof(bool) },
            new wfType { name = "Kerning", Value = false, controlType = typeof(float) },
            new wfType { name = "FontName", Value = "Times new roman", controlType = typeof(string) },
            new wfType { name = "Size", Value = 13, controlType = typeof(float) },
            new wfType { name = "SmallCaps", Value = false, controlType = typeof(bool) },
            new wfType { name = "Spacing", Value = 0, controlType = typeof(float) },
            new wfType { name = "StrikeThrough", Value = false, controlType = typeof(bool) },
            new wfType { name = "Subscript", Value = false, controlType = typeof(bool) },
            new wfType { name = "Superscript", Value = false, controlType = typeof(bool) },
            new wfType { name = "Underline", Value = WdUnderline.wdUnderlineNone, controlType = typeof(WdUnderline) },
            new wfType { name = "UnderlineColor", Value = WdColor.wdColorBlack, controlType = typeof(WdColor) },
        };

        public static readonly wfType[] DefaultParagraphProperties =
        {
            new wfType { name = "LeftIndent", Value = 0, controlType = typeof(float) },
            new wfType { name = "RightIndent", Value = 0, controlType = typeof(float) },
            new wfType { name = "FirstLineIndent", Value = 0, controlType = typeof(float) },
            new wfType { name = "SpaceBefore", Value = 0, controlType = typeof(float) },
            new wfType { name = "SpaceAfter", Value = 0, controlType = typeof(float) },
            new wfType { name = "LineSpacing", Value = 0, controlType = typeof(float) },
            new wfType { name = "LineSpacingRule", Value = WdLineSpacing.wdLineSpace1pt5, controlType = typeof(WdLineSpacing) },
            new wfType { name = "Alignment", Value = WdParagraphAlignment.wdAlignParagraphJustify, controlType = typeof(WdParagraphAlignment) },
            new wfType { name = "KeepTogether", Value = false, controlType = typeof(bool) },
            new wfType { name = "KeepWithNext", Value = false, controlType = typeof(bool) },
            new wfType { name = "PageBreakBefore", Value = false, controlType = typeof(bool) },
            new wfType { name = "WidowControl", Value = false, controlType = typeof(bool) },
            new wfType { name = "OutlineLevel", Value = WdOutlineLevel.wdOutlineLevelBodyText, controlType = typeof(WdOutlineLevel) },
            new wfType { name = "MirrorIndents", Value = false, controlType = typeof(bool) },
            new wfType { name = "AutoAdjustRightIndent", Value = false, controlType = typeof(bool) },
            new wfType { name = "NoLineNumber", Value = false, controlType = typeof(bool) },
        };
        public static readonly wfType[] DefaultStyleProperties =
        {
            new wfType { name = "QuickStyle", Value = false, controlType = typeof(bool) },
            new wfType { name = "Description", Value = "Auto Style", controlType = typeof(string) },
            new wfType { name = "LanguageID", Value = WdLanguageID.wdEnglishUS, controlType = typeof(WdLanguageID) },
            new wfType { name = "BaseStyle", Value = "Normal", controlType = typeof(string) },
            new wfType { name = "type", Value = WdStyleType.wdStyleTypeParagraph, controlType = typeof(WdStyleType) },
            new wfType { name = "AutomaticallyUpdate", Value = false, controlType = typeof(bool) },
        };
        private static Dictionary<string, object> GetModifiedProperties(
            dynamic currentObj,
            dynamic baseObj,
            wfType[] properties)
        {
            var result = new Dictionary<string, object>();

            foreach (var prop in properties)
            {
                try
                {
                    var currentValue = GetPropertyValue(currentObj, prop.name);
                    var baseValue = GetPropertyValue(baseObj, prop.name);

                    if (!ValuesAreEqual(currentValue, baseValue))
                    {
                        result[prop.name] = currentValue;
                    }
                }
                catch { /* Xử lý exception nếu cần */ }
            }

            return result;
        }

        // Hàm lấy giá trị property với xử lý lỗi
        private static object GetPropertyValue(dynamic obj, string propertyName)
        {
            try
            {
                return obj.GetType().GetProperty(propertyName)?.GetValue(obj);
            }
            catch
            {
                return null;
            }
        }

        // Hàm so sánh giá trị
        private static bool ValuesAreEqual(object val1, object val2)
        {
            if (val1 == null && val2 == null) return true;
            if (val1 == null || val2 == null) return false;
            return val1.Equals(val2);
        }
    }
}
