using System;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;

namespace TextAutomation
{
    /// <summary>
    /// Interaction logic for ruleEdit.xaml
    /// </summary>
    public partial class ruleEdit : Window
    {
        private Rules _originalRule = new Rules();
        public Rules _clonedRule = new Rules();
        public ruleEdit(Rules _Rule)
        {
            this._clonedRule = _Rule;
            copyContext();
            InitializeComponent();
            DataContext = _originalRule;
        }
        public void copyContext()
        {
            _originalRule.name = _clonedRule.name;
            _originalRule.description = _clonedRule.description;
            _originalRule.priority = _clonedRule.priority;
            _originalRule.isEnabled = _clonedRule.isEnabled;
            _originalRule.indexPattern = _clonedRule.indexPattern;
            _originalRule.regexPattern = _clonedRule.regexPattern;
            _originalRule.isCaseSensitive = _clonedRule.isCaseSensitive;
            _originalRule.isBold = _clonedRule.isBold;
            _originalRule.isItalic = _clonedRule.isItalic;
            _originalRule.targetStyle = _clonedRule.targetStyle;
            _originalRule.level = _clonedRule.level;
        }

        private void btnReset_Click(object sender, RoutedEventArgs e)
        {
            copyContext();
        }

        private void btnOK_Click(object sender, RoutedEventArgs e)
        {
            _clonedRule = _originalRule;
            DialogResult = true;
            Close();
        }

        private void btnCancel_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }

        private void cbRegexPattern_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if(cbRegexPattern.SelectedIndex < WorkflowNode.listPattern.Count)
            {
                _originalRule.regexPattern = WorkflowNode.listPattern[cbRegexPattern.SelectedIndex];
                tbRegexPattern.Text = WorkflowNode.listPattern[cbRegexPattern.SelectedIndex];
            }else
            {
                tbRegexPattern.Text = "";
            }

        }
    }
    public class msoBoolToIndexConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is msoBool boolValue)
            {
                switch (boolValue)
                {
                    case msoBool.msoNone:
                        return 0;
                    case msoBool.msoTrue:
                        return 1;
                    case msoBool.msoFalse:
                        return 2;
                    default:
                        return 0; // Default case  
                }
            }
            return 0; // Default return for invalid input  
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is int index)
            {
                switch (index)
                {
                    case 0:
                        return msoBool.msoNone;
                    case 1:
                        return msoBool.msoTrue;
                    case 2:
                        return msoBool.msoFalse;
                    default:
                        return msoBool.msoNone; // Default case  
                }
            }
            return msoBool.msoNone; // Default return for invalid input  
        }
    }
}
