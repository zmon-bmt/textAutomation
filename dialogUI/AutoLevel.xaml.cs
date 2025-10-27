using wordApp = Microsoft.Office.Interop.Word;
using System.Windows;
using System.Windows.Controls;
//using static System.Net.Mime.MediaTypeNames;
using System.Runtime.InteropServices;
using System.IO;
using System.Text;
using System;
using System.Collections.Generic;
using System.Linq;
//using Microsoft.Office.Interop.Word;

namespace TextAutomation
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class autoLevels : Window
    {
        private Workflows workflowList = Globals.Ribbons.Ribbon1.workflowList;
        private string workflowPath = ConfigHelper.GetConfigPath("workflow.json");
        private string logPath = ConfigHelper.GetConfigPath("log.txt");
        private string originalWorkflowListJson = Globals.Ribbons.Ribbon1.originalWorkflowListJson;
        public autoLevels()
        {
            InitializeComponent();
            //DataContext = workflowList;
            LoadWorkflows();
            File.WriteAllText(Globals.Ribbons.Ribbon1.logPath, String.Empty, System.Text.Encoding.UTF8);
        }
        protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
        {
            base.OnClosing(e);
            if (IsWorkflowListModified())
            {
                var result = MessageBox.Show(
                    "There are unsaved changes. Do you want to save them before closing?",
                    "Unsaved Changes",
                    MessageBoxButton.YesNoCancel,
                    MessageBoxImage.Warning
                );

                if (result == MessageBoxResult.Yes)
                {
                    btnSave_Click(this, new RoutedEventArgs()); // Gọi hàm lưu
                }
                else if (result == MessageBoxResult.Cancel)
                {
                    e.Cancel = true; // Hủy đóng cửa sổ
                }
            }
        }

        private void LoadWorkflows()
        {
            try
            {
                //originalWorkflowListJson = System.IO.File.ReadAllText(workflowPath);
                //workflowList = Newtonsoft.Json.JsonConvert.DeserializeObject<Workflows>(originalWorkflowListJson);
                if (workflowList == null) return;
                // Fix: Use the 'workflows' property of the 'Workflows' class  
                foreach (Workflow workflow in workflowList.workflows)
                {
                    ComboBoxItem item = new ComboBoxItem();
                    item.Content = workflow.flowName;
                    cbFlows.Items.Add(item);
                }
                if (cbFlows.Items.Count > 0)
                {
                    cbFlows.SelectedIndex = 0;
                    DataContext = workflowList.workflows[0];
                }
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Error loading workflows: {ex.Message}", "Error");
            }
        }
        private bool IsWorkflowListModified()
        {
            // So sánh trạng thái hiện tại với trạng thái ban đầu
            string currentWorkflowListJson = Newtonsoft.Json.JsonConvert.SerializeObject(workflowList, Newtonsoft.Json.Formatting.Indented);
            return !string.Equals(originalWorkflowListJson, currentWorkflowListJson, StringComparison.Ordinal);
        }
        private void cbFlows_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (cbFlows.SelectedItem != null)
            {
                DataContext = workflowList.workflows[cbFlows.SelectedIndex];
            }
        }

        private void btnAdd_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Prompt user for a new workflow name  
                string newWorkflowName = "New Workflow";

                // Add the new workflow to the list
                List<Rules> listRules = new List<Rules>();
                listRules.Add(WorkflowNode.templateRules);
                Workflow newWorkflow = new Workflow { flowName = newWorkflowName, rules = listRules, flowDescription = "Description of the workflow" };
                workflowList.workflows.Add(newWorkflow);

                // Update the ComboBox  
                ComboBoxItem newItem = new ComboBoxItem { Content = newWorkflowName };
                cbFlows.Items.Add(newItem);
                cbFlows.SelectedIndex = cbFlows.Items.Count - 1;

                MessageBox.Show("Workflow added successfully.", "Success");
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Error adding workflow: {ex.Message}", "Error");
            }
        }

        private void btnDelete_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (workflowList.workflows.Count <= 1)
                {
                    MessageBox.Show("Cannot delete the last workflow.", "Warning");
                    return;
                }
                int selectedIndex = cbFlows.SelectedIndex;
                if (selectedIndex >= 0 && selectedIndex < workflowList.workflows.Count)
                {
                    workflowList.workflows.RemoveAt(selectedIndex);
                    cbFlows.Items.RemoveAt(selectedIndex);
                    cbFlows.SelectedIndex = 0;
                    DataContext = workflowList.workflows[0];
                    MessageBox.Show("Workflow deleted successfully.", "Success");
                }
                else
                {
                    MessageBox.Show("No workflow selected to delete.", "Warning");
                }
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Error deleting workflow: {ex.Message}", "Error");
            }
        }

        private void btnSave_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (workflowList != null)
                {
                    string json = Newtonsoft.Json.JsonConvert.SerializeObject(workflowList, Newtonsoft.Json.Formatting.Indented);
                    originalWorkflowListJson = json;
                    System.IO.File.WriteAllText(workflowPath, json);
                    MessageBox.Show("Workflows saved successfully.", "Success");
                }
                else
                {
                    MessageBox.Show("No workflows to save.", "Warning");
                }
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Error saving workflows: {ex.Message}", "Error");
            }
        }

        private void btnImport_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Open a OpenFileDialog to select the import file  
                Microsoft.Win32.OpenFileDialog openFileDialog = new Microsoft.Win32.OpenFileDialog
                {
                    Filter = "JSON Files (*.json)|*.json|All Files (*.*)|*.*",
                    Title = "Import Workflows"
                };

                if (openFileDialog.ShowDialog() == true)
                {
                    // Read the JSON from the selected file  
                    string importedJson = System.IO.File.ReadAllText(openFileDialog.FileName);

                    // Deserialize the imported workflows  
                    Workflows importedWorkflows = Newtonsoft.Json.JsonConvert.DeserializeObject<Workflows>(importedJson);

                    if (importedWorkflows != null && importedWorkflows.workflows != null)
                    {
                        // Append the imported workflows to the current list  
                        workflowList.workflows.AddRange(importedWorkflows.workflows);

                        // Update the ComboBox with the new workflows  
                        foreach (Workflow workflow in importedWorkflows.workflows)
                        {
                            ComboBoxItem item = new ComboBoxItem();
                            item.Content = workflow.flowName;
                            cbFlows.Items.Add(item);
                        }

                        MessageBox.Show("Workflows imported successfully.", "Success");
                    }
                    else
                    {
                        MessageBox.Show("No valid workflows found in the selected file.", "Warning");
                    }
                }
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Error importing workflows: {ex.Message}", "Error");
            }
        }

        private void btnExport_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Open a SaveFileDialog to specify the export file path  
                Microsoft.Win32.SaveFileDialog saveFileDialog = new Microsoft.Win32.SaveFileDialog
                {
                    Filter = "JSON Files (*.json)|*.json|All Files (*.*)|*.*",
                    Title = "Export Workflows",
                    FileName = "workflows.json"
                };

                if (saveFileDialog.ShowDialog() == true)
                {
                    // Serialize the workflows to JSON  
                    string json = Newtonsoft.Json.JsonConvert.SerializeObject(workflowList, Newtonsoft.Json.Formatting.Indented);

                    // Write the JSON to the selected file  
                    System.IO.File.WriteAllText(saveFileDialog.FileName, json);

                    MessageBox.Show("Workflows exported successfully.", "Success");
                }
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Error exporting workflows: {ex.Message}", "Error");
            }
        }

        private void btnRun_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Khởi tạo Word application
                wordApp.Application oWord = new wordApp.Application();
                wordApp.Document doc = oWord.Documents.Open(@"D:\Software\wfAutoUI\gemini prompt.docx");
                if (doc == null) return;

                // Cấu hình ban đầu
                oWord.Visible = true;
                oWord.Activate();
                oWord.ScreenUpdating = false;
                oWord.DisplayAlerts = wordApp.WdAlertLevel.wdAlertsNone;
                doc.TrackRevisions = false;
                doc.SpellingChecked = false;
                doc.GrammarChecked = false;

                // Bắt đầu undo record
                wordApp.UndoRecord undoRecord = oWord.UndoRecord;
                undoRecord.StartCustomRecord("wfAutoUI");

                // Chuẩn bị dữ liệu cần thiết
                var currentWorkflow = workflowList.workflows[cbFlows.SelectedIndex];
                //var rules = currentWorkflow.rules.Where(r => r.isEnabled).OrderBy(r => r.priority).ToList();
                var rules = currentWorkflow.rules.Where(r => r.isEnabled).ToList();
                var logContent = new StringBuilder();

                // Lấy tất cả paragraphs một lần
                var paragraphs = doc.Paragraphs.Cast<wordApp.Paragraph>().ToList();

                // Xử lý song song với Parallel.ForEach (cho tài liệu rất lớn)
                System.Threading.Tasks.Parallel.ForEach(paragraphs, paragraph =>
                {
                    // Kiểm tra điều kiện bỏ qua
                    if (currentWorkflow.isSkipTable && (bool)paragraph.Range.Information[wordApp.WdInformation.wdWithInTable])
                        return;

                    if (currentWorkflow.isSkipInlineShape && paragraph.Range.InlineShapes.Count > 0)
                        return;

                    if (currentWorkflow.isSkipLeveling && (int)paragraph.OutlineLevel > 0 && (int)paragraph.OutlineLevel <= 9)
                        return;

                    if (string.IsNullOrWhiteSpace(paragraph.Range.Text))
                        return;

                    // Lưu trữ text một lần để tránh truy cập COM nhiều lần
                    string paragraphText = paragraph.Range.Text.Trim();
                    wordApp.Range paragraphRange = paragraph.Range;

                    // Kiểm tra từng rule
                    foreach (Rules rule in rules)
                    {
                        int check = rule.CheckCondition(paragraphRange);
                        logContent.AppendLine($"{check} -> {paragraphText}->{rule.name}");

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
                                paragraph.OutlineLevel = (wordApp.WdOutlineLevel)rule.level;
                            }
                            break;
                        }
                    }
                });

                // Ghi log một lần
                File.AppendAllText(logPath, logContent.ToString(), System.Text.Encoding.UTF8);

                // Kết thúc và dọn dẹp
                undoRecord.EndCustomRecord();
                oWord.DisplayAlerts = wordApp.WdAlertLevel.wdAlertsAll;
                oWord.ScreenUpdating = true;

                // Giải phóng COM objects
                //Marshal.ReleaseComObject(paragraphs);
                //Marshal.ReleaseComObject(doc);
                //Marshal.ReleaseComObject(oWord);

                MessageBox.Show("Rules applied successfully.", "Success");
            }
            catch (COMException ex)
            {
                MessageBox.Show($"Error accessing Word application: {ex.Message}", "Error");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Unexpected error: {ex.Message}", "Error");
            }
        }

        private void btnRuleEdit_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (!checkWorkFlow()) { return; }
                if (flowLists.SelectedIndex==-1)
                {
                    flowLists.SelectedIndex = flowLists.Items.Count - 1;
                }

                ruleEdit ruleEditWindow = new ruleEdit(workflowList.workflows[cbFlows.SelectedIndex].rules[flowLists.SelectedIndex]); // Assuming RuleEdit is the form for editing rules  
                if (ruleEditWindow.ShowDialog() == true)
                {
                    workflowList.workflows[cbFlows.SelectedIndex].rules[flowLists.SelectedIndex] = ruleEditWindow._clonedRule;
                    DataContext = null;
                    DataContext = workflowList.workflows[cbFlows.SelectedIndex];
                }
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Error editing rule: {ex.Message}", "Error");
            }
        }

        private void btnRuleAdd_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (!checkWorkFlow()) { return; }

                // Add the rule to the selected workflow  
                workflowList.workflows[cbFlows.SelectedIndex].rules.Add(WorkflowNode.templateRules);
                flowLists.SelectedIndex = workflowList.workflows[cbFlows.SelectedIndex].rules.Count - 1;
                btnRuleEdit_Click(sender, e);
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Error adding rule: {ex.Message}", "Error");
            }
        }

        private void btnRuleDelete_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (!checkWorkFlow()) { return; }

                int selectedRuleIndex = flowLists.SelectedIndex;
                if (selectedRuleIndex < 0 || selectedRuleIndex >= workflowList.workflows[cbFlows.SelectedIndex].rules.Count)
                {
                    MessageBox.Show("No rule selected to delete.", "Warning");
                    return;
                }

                // Confirm deletion  
                var result = MessageBox.Show("Are you sure you want to delete the selected rule?", "Confirm Deletion", MessageBoxButton.YesNo, MessageBoxImage.Question);
                if (result == MessageBoxResult.Yes)
                {
                    workflowList.workflows[cbFlows.SelectedIndex].rules.RemoveAt(selectedRuleIndex);

                    // Refresh the DataContext to reflect changes  
                    DataContext = null;
                    DataContext = workflowList.workflows[cbFlows.SelectedIndex];
                    //MessageBox.Show("Rule deleted successfully.", "Success");
                }
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Error deleting rule: {ex.Message}", "Error");
            }
        }

        private void btnRuleMoveUp_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if(!checkWorkFlow()){ return; }
                int selectedWorkflowIndex = cbFlows.SelectedIndex;
                int selectedRuleIndex = flowLists.SelectedIndex;
                if (selectedRuleIndex <= 0 || selectedRuleIndex >= workflowList.workflows[selectedWorkflowIndex].rules.Count)
                {
                    MessageBox.Show("No rule selected or rule is already at the top.", "Warning");
                    return;
                }

                // Swap the selected rule with the one above it  
                var rules = workflowList.workflows[selectedWorkflowIndex].rules;
                var temp = rules[selectedRuleIndex];
                rules[selectedRuleIndex] = rules[selectedRuleIndex - 1];
                rules[selectedRuleIndex - 1] = temp;
                flowLists.SelectedIndex = selectedRuleIndex - 1;
                DataContext = null;
                DataContext = workflowList.workflows[selectedWorkflowIndex];

                //MessageBox.Show("Rule moved up successfully.", "Success");
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Error moving rule up: {ex.Message}", "Error");
            }
        }

        private void btnRuleMoveDown_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (!checkWorkFlow()) { return; }
                int selectedWorkflowIndex = cbFlows.SelectedIndex;
                int selectedRuleIndex = flowLists.SelectedIndex;
                if (selectedRuleIndex < 0 || selectedRuleIndex >= workflowList.workflows[selectedWorkflowIndex].rules.Count - 1)
                {
                    MessageBox.Show("No rule selected or rule is already at the bottom.", "Warning");
                    return;
                }

                // Swap the selected rule with the one below it  
                var rules = workflowList.workflows[selectedWorkflowIndex].rules;
                var temp = rules[selectedRuleIndex];
                rules[selectedRuleIndex] = rules[selectedRuleIndex + 1];
                rules[selectedRuleIndex + 1] = temp;
                flowLists.SelectedIndex = selectedRuleIndex + 1;
                DataContext = null;
                DataContext = workflowList.workflows[selectedWorkflowIndex];
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Error moving rule down: {ex.Message}", "Error");
            }
        }

        private void tbFlowName_LostFocus(object sender, RoutedEventArgs e)
        {
            int index = cbFlows.SelectedIndex;
            if (index >= 0 && index < cbFlows.Items.Count)
            {
                ComboBoxItem item = (ComboBoxItem)cbFlows.Items[index];
                item.Content = tbFlowName.Text;
            }
        }
        private bool checkWorkFlow()
        {
            if (workflowList == null || workflowList.workflows.Count == 0)
            {
                MessageBox.Show("No workflows available.", "Warning");
                return false;
            }

            int selectedWorkflowIndex = cbFlows.SelectedIndex;
            if (selectedWorkflowIndex < 0 || selectedWorkflowIndex >= workflowList.workflows.Count)
            {
                MessageBox.Show("Workflow selected mistake.", "Warning");
                return false;
            }
            return true;
        }

        private void btnDuplicate_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (!checkWorkFlow()) { return; }

                // Get the currently selected workflow  
                int selectedWorkflowIndex = cbFlows.SelectedIndex;
                var currentWorkflow = workflowList.workflows[selectedWorkflowIndex];

                // Create a deep copy of the current workflow  
                var duplicatedWorkflow = Newtonsoft.Json.JsonConvert.DeserializeObject<Workflow>(
                    Newtonsoft.Json.JsonConvert.SerializeObject(currentWorkflow)
                );

                // Modify the name of the duplicated workflow to make it unique  
                duplicatedWorkflow.flowName = $"{currentWorkflow.flowName} - Copy";

                // Add the duplicated workflow to the list  
                workflowList.workflows.Add(duplicatedWorkflow);

                // Update the ComboBox  
                ComboBoxItem newItem = new ComboBoxItem { Content = duplicatedWorkflow.flowName };
                cbFlows.Items.Add(newItem);
                cbFlows.SelectedIndex = cbFlows.Items.Count - 1;

                MessageBox.Show("Workflow duplicated successfully.", "Success");
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Error duplicating workflow: {ex.Message}", "Error");
            }
        }
    }
}