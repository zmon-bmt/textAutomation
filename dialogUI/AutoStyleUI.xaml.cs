using Microsoft.Office.Interop.Word;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System;
using System.Windows;
using System.Linq;
using Application = Microsoft.Office.Interop.Word.Application; // Tránh nhầm lẫn với System.Windows.Application
using Style = Microsoft.Office.Interop.Word.Style; // Tránh nhầm lẫn với System.Windows.Style
using System.Reflection; // Thêm using này


namespace TextAutomation
{
    /// <summary>
    /// Interaction logic for AutoStyleUI.xaml
    /// </summary>

    public partial class autoStylesUI : System.Windows.Window
    {
        // Collection để hiển thị trong ListView
        public ObservableCollection<SelectableStyleViewModel> StylesToDisplay { get; set; }

        // Tham chiếu đến tài liệu Word cần áp dụng style
        private readonly Document _wordDocument;
        private readonly Application _wordApp;


        // Constructor nhận danh sách style gốc và tài liệu Word
        public autoStylesUI(IEnumerable<userStyle> availableStyles, Document targetDocument)
        {
            InitializeComponent();
            _wordDocument = targetDocument ?? throw new ArgumentNullException(nameof(targetDocument));
            _wordApp = _wordDocument.Application; // Lấy Application từ Document

            StylesToDisplay = new ObservableCollection<SelectableStyleViewModel>();
            if (availableStyles != null)
            {
                foreach (var style in availableStyles)
                {
                    // Chỉ thêm những style có NameLocal hợp lệ
                    if (!string.IsNullOrWhiteSpace(style.NameLocal))
                    {
                        StylesToDisplay.Add(new SelectableStyleViewModel(style));
                    }
                }
            }

            this.DataContext = this; // Set DataContext để binding ItemsSource hoạt động
        }

        private void CheckAll_Click(object sender, RoutedEventArgs e)
        {
            foreach (var item in StylesToDisplay)
            {
                item.IsSelected = true;
            }
        }

        private void UncheckAll_Click(object sender, RoutedEventArgs e)
        {
            foreach (var item in StylesToDisplay)
            {
                item.IsSelected = false;
            }
        }

        private void Apply_Click(object sender, RoutedEventArgs e)
        {
            var selectedStyles = StylesToDisplay.Where(vm => vm.IsSelected).Select(vm => vm.OriginalStyle).ToList();

            if (!selectedStyles.Any())
            {
                MessageBox.Show("Please select at least one style to apply.", "No Styles Selected", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            int successCount = 0;
            int errorCount = 0;
            List<string> errors = new List<string>();

            // Tắt cập nhật màn hình Word để tăng tốc
            bool originalScreenUpdating = _wordApp.ScreenUpdating;
            _wordApp.ScreenUpdating = false;

            try
            {
                foreach (var styleData in selectedStyles)
                {
                    try
                    {
                        CreateOrUpdateStyle(styleData, _wordDocument);
                        successCount++;
                    }
                    catch (Exception ex)
                    {
                        errorCount++;
                        errors.Add($"Error applying style '{styleData.NameLocal}': {ex.Message}");
                        // Ghi log chi tiết hơn nếu cần
                        // System.Diagnostics.Debug.WriteLine($"Error applying style '{styleData.NameLocal}': {ex.ToString()}");
                    }
                }
            }
            finally
            {
                // Bật lại cập nhật màn hình Word
                _wordApp.ScreenUpdating = originalScreenUpdating;
            }


            // Hiển thị kết quả
            string message = $"Successfully applied {successCount} style(s).";
            if (errorCount > 0)
            {
                message += $"\nFailed to apply {errorCount} style(s):\n- " + string.Join("\n- ", errors);
                MessageBox.Show(message, "Apply Styles Result", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            else
            {
                MessageBox.Show(message, "Apply Styles Result", MessageBoxButton.OK, MessageBoxImage.Information);
            }

            // Đóng cửa sổ sau khi áp dụng (tùy chọn)
            this.DialogResult = true; // Hoặc this.Close();
            this.Close();
        }

        private void Cancel_Click(object sender, RoutedEventArgs e)
        {
            this.DialogResult = false; // Đặt DialogResult thành false khi hủy
            this.Close();
        }
        private void CreateOrUpdateStyle(userStyle styleData, Document doc)
        {
            if (string.IsNullOrWhiteSpace(styleData.NameLocal))
            {
                throw new ArgumentException("Style name cannot be empty.");
            }

            Style wordStyle = null;
            bool styleExists = false;

            // Kiểm tra xem style đã tồn tại chưa
            try
            {
                // Sử dụng indexer để truy cập, nếu không tồn tại sẽ ném lỗi COMException
                wordStyle = doc.Styles[styleData.NameLocal];
                styleExists = true;
            }
            catch (Exception) // WD_E_STYLE_NOT_FOUND (approximate)
            {
                styleExists = false;
                // Lỗi style không tồn tại, sẽ tạo mới bên dưới
            }
            //catch (Exception ex)
            //{
            //    // Lỗi khác khi truy cập style
            //    throw new Exception($"Error checking existence of style '{styleData.NameLocal}'.", ex);
            //}


            // Nếu chưa tồn tại, tạo mới
            if (!styleExists)
            {
                // Xác định kiểu style (Paragraph hoặc Character)
                WdStyleType styleType = WdStyleType.wdStyleTypeParagraph; // Mặc định
                if (styleData.styleProperties.TryGetValue("type", out object typeObj))
                {
                    // Cần chuyển đổi từ string/int/enum trong object sang WdStyleType
                    if (typeObj is WdStyleType wdType) styleType = wdType;
                    else if (Enum.TryParse<WdStyleType>(typeObj?.ToString(), true, out WdStyleType parsedType)) styleType = parsedType;
                    // Thêm xử lý nếu typeObj là int nếu cần
                }
                wordStyle = doc.Styles.Add(styleData.NameLocal, styleType);
            }

            if (wordStyle == null)
            {
                throw new Exception($"Failed to create or find style '{styleData.NameLocal}'.");
            }


            // --- Áp dụng các thuộc tính chung của Style ---
            ApplyStyleProperties(wordStyle, styleData.styleProperties, doc);

            // --- Áp dụng Font ---
            if (styleData.fontProperties != null && styleData.fontProperties.Any())
            {
                ApplyFontProperties(wordStyle.Font, styleData.fontProperties);
            }

            // --- Áp dụng Paragraph Format ---
            // Chỉ áp dụng nếu là Paragraph style
            if (wordStyle.Type == WdStyleType.wdStyleTypeParagraph || wordStyle.Type == WdStyleType.wdStyleTypeTable) // Table style cũng có para format
            {
                if (styleData.paragraphProperties != null && styleData.paragraphProperties.Any())
                {
                    ApplyParagraphProperties(wordStyle.ParagraphFormat, styleData.paragraphProperties);
                }

                // --- Áp dụng TabStops (chỉ cho Paragraph) ---
                if (wordStyle.Type == WdStyleType.wdStyleTypeParagraph)
                {
                    ApplyTabStops(wordStyle.ParagraphFormat, styleData);
                }
            }


        }
        private void ApplyTabStops(ParagraphFormat paraFormat, userStyle styleData)
        {
            try
            {
                // Luôn xóa các tab cũ trước khi thêm mới
                paraFormat.TabStops.ClearAll();

                if (styleData.IsTabstopPosition && styleData.tabstops != null)
                {
                    foreach (var tab in styleData.tabstops)
                    {
                        // Vị trí tab trong Word là points
                        // Giả sử styleData.tabstops.Position đã là points
                        float positionInPoints = tab.Position;
                        // Nếu Position là đơn vị khác (vd: inches), cần chuyển đổi:
                        // float positionInPoints = InchesToPoints(tab.Position);

                        paraFormat.TabStops.Add(positionInPoints, tab.Alignment, tab.Leader);
                    }
                }
                // else if (!styleData.IsTabstopPosition && styleData.tabstopsAuto != null) {
                //     // Xử lý logic "Tab by column" phức tạp hơn,
                //     // cần tính toán vị trí dựa trên Columns, MarginLeft, etc.
                //     // Tạm thời bỏ qua phần này để đơn giản hóa.
                // }
            }
            catch (Exception ex)
            {
                // Ghi log lỗi nếu không áp dụng được TabStops
                System.Diagnostics.Debug.WriteLine($"Error applying TabStops for style '{styleData.NameLocal}': {ex.Message}");
            }
        }
        private void ApplyPropertiesWithReflection(object targetWordObject, Dictionary<string, object> properties, Func<string, float, float> unitConverter = null)
        {
            if (targetWordObject == null || properties == null || !properties.Any())
            {
                return;
            }

            Type targetType = targetWordObject.GetType();

            foreach (var kvp in properties)
            {
                string propertyName = kvp.Key;
                object sourceValue = kvp.Value;

                if (sourceValue == null) continue; // Bỏ qua giá trị null

                try
                {
                    // Tìm PropertyInfo, không phân biệt chữ hoa/thường
                    PropertyInfo propInfo = targetType.GetProperty(propertyName, BindingFlags.Instance | BindingFlags.Public | BindingFlags.IgnoreCase);

                    if (propInfo != null && propInfo.CanWrite)
                    {
                        Type propertyType = propInfo.PropertyType;
                        object convertedValue = null;
                        bool conversionSuccess = false;

                        // Cố gắng chuyển đổi kiểu dữ liệu
                        if (TryConvertValue(sourceValue, propertyType, out convertedValue))
                        {
                            // Áp dụng chuyển đổi đơn vị nếu cần và có thể
                            if (propertyType == typeof(float) && unitConverter != null && convertedValue is float floatVal)
                            {
                                try
                                {
                                    convertedValue = unitConverter(propertyName, floatVal);
                                    conversionSuccess = true;
                                }
                                catch (Exception unitEx)
                                {
                                    System.Diagnostics.Debug.WriteLine($"Warning: Unit conversion failed for property '{propertyName}'. {unitEx.Message}");
                                    conversionSuccess = false; // Đánh dấu thất bại nếu converter lỗi
                                }

                            }
                            else
                            {
                                conversionSuccess = true;
                            }
                        }


                        // Nếu chuyển đổi thành công, gán giá trị
                        if (conversionSuccess)
                        {
                            try
                            {
                                propInfo.SetValue(targetWordObject, convertedValue, null);
                            }
                            catch (Exception setEx)
                            {
                                // Lỗi khi gán giá trị (có thể do giá trị không hợp lệ cho Word)
                                System.Diagnostics.Debug.WriteLine($"Warning: Could not set property '{propertyName}' on {targetType.Name}. Value: '{convertedValue}'. Error: {setEx.Message}");
                            }
                        }
                        else
                        {
                            System.Diagnostics.Debug.WriteLine($"Warning: Type conversion failed for property '{propertyName}' on {targetType.Name}. Source type: {sourceValue.GetType().Name}, Target type: {propertyType.Name}, Value: '{sourceValue}'.");
                        }
                    }
                    // else: Property không tồn tại hoặc không thể ghi, bỏ qua (hoặc ghi log nếu muốn)
                    // else if (propInfo == null) { System.Diagnostics.Debug.WriteLine($"Debug: Property '{propertyName}' not found on {targetType.Name}."); }

                }
                catch (Exception ex)
                {
                    // Lỗi chung khi xử lý thuộc tính
                    System.Diagnostics.Debug.WriteLine($"Error processing property '{propertyName}' for {targetType.Name}: {ex.Message}");
                }
            }
        }

        // Hàm helper chuyển đổi kiểu (cần được cải tiến từ trước)
        private bool TryConvertValue(object sourceValue, Type targetType, out object result)
        {
            result = null;
            if (sourceValue == null) return false; // Không chuyển đổi null

            try
            {
                // 1. Nếu kiểu đã khớp
                if (targetType.IsAssignableFrom(sourceValue.GetType()))
                {
                    result = sourceValue;
                    return true;
                }

                // 2. Xử lý Enum
                if (targetType.IsEnum)
                {
                    if (TryConvertToEnum(sourceValue, targetType, out object enumResult)) // Helper chuyển đổi Enum riêng
                    {
                        result = enumResult;
                        return true;
                    }
                    return false; // Không chuyển được Enum
                }

                // 3. Xử lý Boolean sang Int (cho Word)
                // Word thường dùng 0 cho False, -1 (hoặc 1) cho True (MsoTriState)
                if (targetType == typeof(int) || targetType == typeof(short)) // Word hay dùng kiểu số nguyên nhỏ
                {
                    if (TryConvertToBool(sourceValue, out bool boolValue))
                    {
                        result = boolValue ? -1 : 0; // Ưu tiên -1/0 cho True/False trong Word
                                                     // Hoặc result = boolValue ? 1 : 0; nếu thuộc tính cụ thể yêu cầu
                        return true;
                    }
                }

                // 4. Xử lý Số (đặc biệt là float)
                if (targetType == typeof(float))
                {
                    if (TryConvertToFloat(sourceValue, out float floatResult))
                    {
                        result = floatResult;
                        return true;
                    }
                    return false;
                }
                // Thêm xử lý cho double, decimal nếu cần

                // 5. Chuyển đổi chung
                // Cẩn thận với CultureInfo nếu chuyển đổi số hoặc ngày tháng từ string
                result = Convert.ChangeType(sourceValue, targetType, CultureInfo.InvariantCulture);
                return true;
            }
            catch (Exception)
            {
                // Ghi log lỗi chuyển đổi nếu cần, nhưng trả về false
                // System.Diagnostics.Debug.WriteLine($"Conversion Error: Cannot convert '{sourceValue}' ({sourceValue.GetType().Name}) to {targetType.Name}. {ex.Message}");
                result = null;
                return false;
            }
        }

        // Helper chuyển đổi Enum (cần type để gọi Enum.Parse/ToObject)
        private bool TryConvertToEnum(object obj, Type enumType, out object result)
        {
            result = null;
            if (obj == null || !enumType.IsEnum) return false;

            // Nếu đã là kiểu Enum đúng
            if (enumType.IsInstanceOfType(obj)) { result = obj; return true; }

            // Thử parse từ string
            if (obj is string s)
            {
                try { result = Enum.Parse(enumType, s, true); return true; } // true = ignore case
                catch { return false; }
            }
            // Thử chuyển từ kiểu số nguyên
            try
            {
                if (obj is int || obj is long || obj is byte || obj is sbyte || obj is short || obj is ushort || obj is uint || obj is ulong)
                {
                    result = Enum.ToObject(enumType, obj);
                    // Kiểm tra xem giá trị có thực sự hợp lệ trong Enum không (tùy chọn)
                    // if (Enum.IsDefined(enumType, result)) return true; else return false;
                    return true; // Chấp nhận cả giá trị số không có tên tương ứng
                }
            }
            catch { /* Chuyển đổi số thất bại */ }

            return false;
        }

        // --- Cập nhật các hàm Apply... ---

        private void ApplyFontProperties(Font wordFont, Dictionary<string, object> properties)
        {
            // Gọi hàm helper chung, không cần chuyển đổi đơn vị cho Font properties
            ApplyPropertiesWithReflection(wordFont, properties);
        }

        private void ApplyParagraphProperties(ParagraphFormat paraFormat, Dictionary<string, object> properties)
        {
            // Gọi hàm helper chung, cung cấp hàm chuyển đổi đơn vị (Inches to Points)
            ApplyPropertiesWithReflection(paraFormat, properties, (propName, val) => {
                // Chỉ chuyển đổi đơn vị cho các thuộc tính thụt lề
                if (propName.Equals("LeftIndent", StringComparison.OrdinalIgnoreCase) ||
                    propName.Equals("RightIndent", StringComparison.OrdinalIgnoreCase) ||
                    propName.Equals("FirstLineIndent", StringComparison.OrdinalIgnoreCase))
                    // Chỗ này cần xem lại: Nếu dữ liệu lưu đã là Points thì KHÔNG cần chuyển đổi
                    // Nếu dữ liệu lưu là Inches, thì mới cần InchesToPoints
                    // return InchesToPoints(val);
                    return val; // << Giả sử dữ liệu đã là Points
                else
                    return val; // Giữ nguyên các giá trị khác (SpaceBefore/After thường đã là points)
            });
        }

        private void ApplyStyleProperties(Style wordStyle, Dictionary<string, object> properties, Document doc)
        {
            // Xử lý các thuộc tính đặc biệt trước
            object baseStyleObj = null;
            properties.TryGetValue("BaseStyle", out baseStyleObj); // Lấy giá trị ra
            properties.Remove("BaseStyle"); // Xóa khỏi dictionary để không xử lý bằng reflection

            object nextStyleObj = null;
            properties.TryGetValue("NextParagraphStyle", out nextStyleObj);
            properties.Remove("NextParagraphStyle");

            // Gọi hàm reflection cho các thuộc tính còn lại
            ApplyPropertiesWithReflection(wordStyle, properties);

            // Áp dụng các thuộc tính đặc biệt sau
            //if (baseStyleObj is string baseStyleName && !string.IsNullOrWhiteSpace(baseStyleName))
            //{
            //    try { wordStyle.set_BaseStyle(doc.Styles[baseStyleName]); } catch { /* Base style not found */ }
            //}
            //if (nextStyleObj is string nextStyleName && !string.IsNullOrWhiteSpace(nextStyleName))
            //{
            //    try { wordStyle.get_NextParagraphStyle = doc.Styles[nextStyleName]; } catch { /* Next style not found */ }
            //}
        }
        private bool TryConvertToBool(object obj, out bool result)
        {
            result = false;
            if (obj == null) return false;
            if (obj is bool b) { result = b; return true; }
            return bool.TryParse(obj.ToString(), out result);
        }

        private bool TryConvertToFloat(object obj, out float result)
        {
            result = 0f;
            if (obj == null) return false;
            // Cần xử lý dấu thập phân '.' hoặc ',' tùy theo văn hóa hoặc lưu trữ
            // Sử dụng CultureInfo.InvariantCulture để an toàn nhất nếu lưu trữ dùng '.'
            if (obj is float f) { result = f; return true; }
            if (obj is double d) { result = (float)d; return true; }
            if (obj is int i) { result = (float)i; return true; }
            if (obj is long l) { result = (float)l; return true; }
            if (obj is decimal dec) { result = (float)dec; return true; }
            return float.TryParse(obj.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, out result);
        }
    }
}