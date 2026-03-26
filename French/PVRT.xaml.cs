using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using System.IO;
using System.Diagnostics;
using DocumentFormat.OpenXml.Math;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using Xceed.Words.NET;
// Add these aliases for cleaner code
using Word = DocumentFormat.OpenXml.Wordprocessing;
using OpenXml = DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing;
using MessageBox = System.Windows.MessageBox;
using UserControl = System.Windows.Controls.UserControl;
using Brushes= System.Windows.Media.Brushes;
using ComboBox = System.Windows.Controls.ComboBox;
using CheckBox = System.Windows.Controls.CheckBox;
using TextBox = System.Windows.Controls.TextBox;
using Button = System.Windows.Controls.Button;
using Orientation = System.Windows.Controls.Orientation;
using OpenFileDialog = System.Windows.Forms.OpenFileDialog;
using Cursors = System.Windows.Input.Cursors;
using Panel= System.Windows.Controls.Panel;
namespace French
{
    /// <summary>
    /// Interaction logic for PVRT.xaml
    /// </summary>
    public partial class PVRT : UserControl
    {
        private List<FTSEntry> _ftsEntries = new List<FTSEntry>();
        private int _currentFTSNumber = 1;
        private TC _tcControl = null;
        private List<ZoneDataForPVRT> _tcZoneData = new List<ZoneDataForPVRT>();
        private bool _isGridUpdating = false;
        // Add a flag to prevent reentrant calls
        private bool _isProcessingTCUpdate = false;
        // Add these fields to your class
        private int _originalZDACount = 0;
        private int _originalZDMCount = 0;

        // Dictionary to store references to grid controls for easy updates
        private Dictionary<string, List<System.Windows.Controls.Control>> _gridControls = new Dictionary<string, List<System.Windows.Controls.Control>>();

        // FTS Entry class to store each FTS data
        public class FTSEntry
        {
            public int Number { get; set; }
            public string Situation { get; set; }
            public string Definition { get; set; }
            public string ResultatXX { get; set; }
            public string ResultatYYYYY { get; set; }
            public string CombustionTime { get; set; }
        }
        public PVRT()
        {
            InitializeComponent();
            Loaded += PVRT_Loaded;
            // Initialize grid controls dictionary
            _gridControls = new Dictionary<string, List<System.Windows.Controls.Control>>();
        }

        private void PVRT_Loaded(object sender, RoutedEventArgs e)
        {
            // Load project details first
            var projectDetails = LoadProjectDetails();

            // Set the project name
            if (projectDetails.ContainsKey("Project Name"))
            {
                ProjectNameTextBlock.Text = projectDetails["Project Name"];
            }

            // Set the checkbox states based on project details
            SetCheckboxStates(projectDetails);

            // Load CCF details and set the date
            var ccfDetails = LoadCCFDetailsFromFile();
            SetDateFromCCF(ccfDetails);

            // Load and populate participants
            PopulateParticipantsGrid();

            // Then load CCF details and create the dynamic grid
            LoadCCFDetails();
        }
        // Method to set TC control and subscribe to events
        public void SetTCControl(TC tcControl)
        {
            if (_tcControl != null)
            {
                // Unsubscribe from previous control
                _tcControl.ZoneDataChanged -= TC_ZoneDataChanged;
            }

            _tcControl = tcControl;

            if (_tcControl != null)
            {
                // Subscribe to zone data changes
                _tcControl.ZoneDataChanged += TC_ZoneDataChanged;  // <-- This is the problem!

                // Initial data load
                UpdateGridFromTCData();

                Debug.WriteLine("TC control connected for real-time updates");
            }
        }

        // Event handler for TC zone data changes
        // Event handler for TC zone data changes
        private void TC_ZoneDataChanged(object sender, TC.ZoneDataChangedEventArgs e)
        {
            // Prevent reentrant calls
            if (_isProcessingTCUpdate) return;

            _isProcessingTCUpdate = true;

            try
            {
                // Update grid in UI thread
                Dispatcher.BeginInvoke(new Action(() =>
                {
                    try
                    {
                        Debug.WriteLine($"Real-time update: {e.ZoneType}{e.ZoneNumber} changed");
                        UpdateGridFromTCData();
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine($"Error updating grid from TC data: {ex.Message}");
                    }
                    finally
                    {
                        _isProcessingTCUpdate = false;
                    }
                }));
            }
            catch (Exception ex)
            {
                _isProcessingTCUpdate = false;
                Debug.WriteLine($"Error in TC_ZoneDataChanged: {ex.Message}");
            }
        }

        

        // Helper methods to get current ZDA/ZDM counts from existing grid
        private int GetCurrentZDACount()
        {
            // Try to determine ZDA count from existing grid
            // This is a simplified version - you might need better logic
            if (RemarksGrid == null || RemarksGrid.ColumnDefinitions.Count <= 1)
                return 0;

            // Default: assume half are ZDA if we can't determine
            int dynamicColumns = RemarksGrid.ColumnDefinitions.Count - 1;
            return dynamicColumns / 2;
        }

        private int GetCurrentZDMCount()
        {
            if (RemarksGrid == null || RemarksGrid.ColumnDefinitions.Count <= 1)
                return 0;

            int dynamicColumns = RemarksGrid.ColumnDefinitions.Count - 1;
            return dynamicColumns - GetCurrentZDACount();
        }

        // New method to add missing columns without recreating the entire grid
        private void AddMissingColumns(int columnsToAdd)
        {
            if (RemarksGrid == null || columnsToAdd <= 0) return;

            try
            {
                int currentColumnCount = RemarksGrid.ColumnDefinitions.Count;

                for (int i = 0; i < columnsToAdd; i++)
                {
                    int newColumnIndex = currentColumnCount + i;

                    // Add column definition
                    RemarksGrid.ColumnDefinitions.Add(new ColumnDefinition() { Width = new GridLength(150, GridUnitType.Pixel) });

                    // Add content to all rows for the new column
                    AddColumnToAllRows(newColumnIndex);
                }

                // Update borders
                CreateGridBorders(RemarksGrid.ColumnDefinitions.Count);

                Debug.WriteLine($"Added {columnsToAdd} columns to existing grid");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error adding columns: {ex.Message}");
            }
        }

        private void AddColumnToAllRows(int columnIndex)
        {
            // Row 0: Number header
            TextBox headerContent = new TextBox
            {
                Text = " ",
                FontSize = 12,
                VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                BorderThickness = new Thickness(0),
                Background = Brushes.Transparent,
                TextAlignment = System.Windows.TextAlignment.Center
            };
            Grid.SetRow(headerContent, 0);
            Grid.SetColumn(headerContent, columnIndex);
            RemarksGrid.Children.Add(headerContent);

            // Add other rows based on your row structure
            // You'll need to add the appropriate controls for each row type
            AddRowContent(1, columnIndex, "Commentaire", "lalalalalalalalala");
            AddRowContent(2, columnIndex, "Type N°Zone", "ZDA 17");
            AddRowContent(3, columnIndex, "Libellé de zone", "R+1 Local Truc");
            AddRowContent(4, columnIndex, "Point sollicité", "14");
            AddRowContent(5, columnIndex, "Libellé du point", "   ");
            AddFunctionRowContent(6, columnIndex);
            AddCheckboxRowContent(7, columnIndex);
        }
        private void AddRowContent(int rowIndex, int columnIndex, string rowType, string defaultValue)
        {
            // This is a simplified version - adjust based on your actual row creation logic
            TextBox textBox = new TextBox
            {
                Text = defaultValue,
                FontSize = 12,
                VerticalAlignment = VerticalAlignment.Center,
                VerticalContentAlignment = VerticalAlignment.Center,
                Margin = new Thickness(5, 2, 5, 2),
                BorderThickness = new Thickness(0),
                Background = Brushes.Transparent,
                IsHitTestVisible = true,
                Focusable = true,
                ToolTip = "Click to edit"
            };

            Grid.SetRow(textBox, rowIndex);
            Grid.SetColumn(textBox, columnIndex);
            RemarksGrid.Children.Add(textBox);
        }

        private void AddFunctionRowContent(int rowIndex, int columnIndex)
        {
            StackPanel stackPanel = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(5, 2, 5, 2),
                IsHitTestVisible = true
            };

            TextBox zcTextBox = new TextBox
            {
                Text = "ZC 01",
                FontSize = 12,
                Width = 60,
                BorderThickness = new Thickness(0),
                Background = Brushes.Transparent,
                IsHitTestVisible = true,
                Focusable = true,
                ToolTip = "Edit ZC value"
            };

            TextBox zaTextBox = new TextBox
            {
                Text = "ZA 01",
                FontSize = 12,
                Width = 60,
                Margin = new Thickness(10, 0, 0, 0),
                BorderThickness = new Thickness(0),
                Background = Brushes.Transparent,
                IsHitTestVisible = true,
                Focusable = true,
                ToolTip = "Edit ZA value"
            };

            stackPanel.Children.Add(zcTextBox);
            stackPanel.Children.Add(zaTextBox);

            Grid.SetRow(stackPanel, rowIndex);
            Grid.SetColumn(stackPanel, columnIndex);
            RemarksGrid.Children.Add(stackPanel);
        }

        private void AddCheckboxRowContent(int rowIndex, int columnIndex)
        {
            StackPanel stackPanel = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(10, 5, 10, 5),
                IsHitTestVisible = true
            };

            System.Windows.Controls.CheckBox checkBox1 = new System.Windows.Controls.CheckBox
            {
                Style = (System.Windows.Style)FindResource("RedCheckBoxStyle"),
                IsChecked = false, // Default unchecked
                Margin = new Thickness(0, 0, 20, 0),
                ToolTip = "Check/Uncheck result",
                Cursor = Cursors.Hand,
                IsHitTestVisible = true,
                Focusable = true
            };

            stackPanel.Children.Add(checkBox1);

            Grid.SetRow(stackPanel, rowIndex);
            Grid.SetColumn(stackPanel, columnIndex);
            RemarksGrid.Children.Add(stackPanel);
        }
        private void AddParticipantButton_Click(object sender, RoutedEventArgs e)
        {
            InputDialog dialog = new InputDialog();
            dialog.Owner = Window.GetWindow(this); // Get the parent window
            bool? result = dialog.ShowDialog();

            // Refresh participants grid if dialog was closed (even if canceled, in case other instances added data)
            if (result.HasValue)
            {
                PopulateParticipantsGrid();
            }
        }
        private void SetDateFromCCF(Dictionary<string, string> ccfDetails)
        {
            if (ccfDetails.ContainsKey("Date"))
            {
                string formattedDate = FormatDateFromCCF(ccfDetails["Date"]);
                DateTextBox.Text = formattedDate;


            }
            else
            {
                // Set default date or current date
                DateTextBox.Text = DateTime.Now.ToString("dd/MM/yyyy");

            }
        }
        private void SetCheckboxStates(Dictionary<string, string> projectDetails)
        {
            // Set Installation neuve checkbox
            if (projectDetails.ContainsKey("InstallationNeuve"))
            {
                bool isInstallationNeuve = projectDetails["InstallationNeuve"] == "1";
                // You need to add x:Name to your checkboxes in XAML first
                InstallationCheckBox.IsChecked = isInstallationNeuve;
            }

            // Set Extension checkbox
            if (projectDetails.ContainsKey("Extension"))
            {
                bool isExtension = projectDetails["Extension"] == "1";
                ExtensionCheckBox.IsChecked = isExtension;
            }

            // Set Modification checkbox
            if (projectDetails.ContainsKey("Modification"))
            {
                bool isModification = projectDetails["Modification"] == "1";
                ModificationCheckBox.IsChecked = isModification;
            }
        }
        private Dictionary<string, string> LoadCCFDetailsFromFile()
        {
            var ccfDetails = new Dictionary<string, string>();

            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string filePath = System.IO.Path.Combine(projectDirectory, "CCF_details.txt");

                if (File.Exists(filePath))
                {
                    string[] lines = File.ReadAllLines(filePath);

                    foreach (string line in lines)
                    {
                        if (string.IsNullOrWhiteSpace(line) || !line.Contains(':') || line.StartsWith("==="))
                            continue;

                        string[] parts = line.Split(new[] { ':' }, 2);
                        if (parts.Length == 2)
                        {
                            string key = parts[0].Trim();
                            string value = parts[1].Trim();
                            ccfDetails[key] = value;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading CCF details: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }

            return ccfDetails;
        }
        private string FormatDateFromCCF(string dateString)
        {
            if (string.IsNullOrEmpty(dateString) || dateString == "N/A")
                return "dd/mm/yyyy";

            try
            {
                // Try to parse the date - you may need to adjust the format based on how it's saved
                if (DateTime.TryParse(dateString, out DateTime date))
                {
                    return date.ToString("dd/MM/yyyy");
                }

                // If parsing fails, try to handle specific formats
                if (dateString.Contains("/"))
                {
                    // Already in date format, just return it
                    return dateString;
                }

                // If it's in yyyy-MM-dd format
                if (DateTime.TryParseExact(dateString, "yyyy-MM-dd",
                    System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.None, out DateTime formattedDate))
                {
                    return formattedDate.ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error formatting date: {ex.Message}");
            }

            return "dd/mm/yyyy"; // Default fallback
        }
        private void LoadCCFDetails()
        {
            try
            {
                // Default values
                int zda = 0;
                int zdm = 0;

                // First try to get data from TC control if available
                if (_tcControl != null)
                {
                    var counts = _tcControl.GetZoneCounts();
                    zda = counts.zdaCount;
                    zdm = counts.zdmCount;
                    Debug.WriteLine($"Got zone counts from TC: ZDA={zda}, ZDM={zdm}");
                }

                // If TC doesn't have data, try to read from CCF_details.txt
                if (zda == 0 && zdm == 0 && File.Exists("CCF_details.txt"))
                {
                    string[] lines = File.ReadAllLines("CCF_details.txt");
                    foreach (string line in lines)
                    {
                        if (line.StartsWith("ZDA:"))
                            int.TryParse(line.Split(':')[1].Trim(), out zda);
                        else if (line.StartsWith("ZDM:"))
                            int.TryParse(line.Split(':')[1].Trim(), out zdm);
                    }
                    Debug.WriteLine($"Got zone counts from CCF file: ZDA={zda}, ZDM={zdm}");
                }

                // Fallback to default values if still zero
                if (zda == 0 && zdm == 0)
                {
                    zda = 5;
                    zdm = 4;
                    Debug.WriteLine($"Using default zone counts: ZDA={zda}, ZDM={zdm}");
                }

                // Create the dynamic remarks grid
                CreateRemarksGrid(zda, zdm);

                // If we have TC data, populate the grid
                if (_tcControl != null && _tcZoneData.Count == 0)
                {
                    UpdateGridFromTCData();
                }
            }
            catch (Exception ex)
            {
                // Fallback to default values if there's an error
                CreateRemarksGrid(5, 4);
                Debug.WriteLine($"Error loading CCF details: {ex.Message}");
            }
        }
        private Dictionary<string, string> LoadProjectDetails()
        {
            var projectDetails = new Dictionary<string, string>();

            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string filePath = System.IO.Path.Combine(projectDirectory, "ProjectDetails", "Project_details.txt");

                if (File.Exists(filePath))
                {
                    string[] lines = File.ReadAllLines(filePath);

                    foreach (string line in lines)
                    {
                        if (string.IsNullOrWhiteSpace(line) || !line.Contains(':'))
                            continue;

                        string[] parts = line.Split(new[] { ':' }, 2);
                        if (parts.Length == 2)
                        {
                            string key = parts[0].Trim();
                            string value = parts[1].Trim();
                            projectDetails[key] = value;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading project details: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }

            return projectDetails;
        }
        private void CreateRemarksGrid(int zda, int zdm)
        {
            if (RemarksGrid == null) return;

            // Store original counts
            _originalZDACount = zda;
            _originalZDMCount = zdm;

            int totalColumns = zda + zdm + 1; // +1 for the first fixed column

            // Get current data before clearing
            Dictionary<int, Dictionary<int, string>> currentData = null;
            if (RemarksGrid.ColumnDefinitions.Count > 0)
            {
                currentData = SaveCurrentGridData();
            }

            // Clear existing column definitions and children
            RemarksGrid.ColumnDefinitions.Clear();
            RemarksGrid.Children.Clear();
            _gridControls.Clear(); // Clear control references

            // Create column definitions
            RemarksGrid.ColumnDefinitions.Add(new ColumnDefinition() { Width = new GridLength(100, GridUnitType.Pixel) });

            for (int i = 0; i < totalColumns - 1; i++)
            {
                RemarksGrid.ColumnDefinitions.Add(new ColumnDefinition() { Width = new GridLength(150, GridUnitType.Pixel) });
            }

            // Create rows if not already created
            if (RemarksGrid.RowDefinitions.Count == 0)
            {
                for (int i = 0; i < 8; i++) // 8 rows total
                {
                    RemarksGrid.RowDefinitions.Add(new RowDefinition() { Height = GridLength.Auto });
                }
            }

            // Create headers and content
            CreateHeaderRow(zda, zdm);
            CreateContentRows(zda, zdm, totalColumns);
            CreateGridBorders(totalColumns);

           
        }

        private Dictionary<int, Dictionary<int, string>> SaveCurrentGridData()
        {
            var data = new Dictionary<int, Dictionary<int, string>>();

            foreach (UIElement child in RemarksGrid.Children)
            {
                int row = Grid.GetRow(child);
                int col = Grid.GetColumn(child);

                if (!data.ContainsKey(row))
                    data[row] = new Dictionary<int, string>();

                data[row][col] = GetContentFromElement(child);
            }

            return data;
        }

       
        private void CreateContentRows(int zda, int zdm, int totalColumns)
        {
            // Row 0: Number (already has headers, now add content)
            for (int col = 1; col < totalColumns; col++)
            {
                TextBox content = new TextBox
                {
                    Text = " ",
                    FontSize = 12,
                    VerticalAlignment = VerticalAlignment.Center,
                    HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                    BorderThickness = new Thickness(0),
                    Background = Brushes.Transparent,
                    TextAlignment = System.Windows.TextAlignment.Center
                };
                Grid.SetRow(content, 0);
                Grid.SetColumn(content, col);
                RemarksGrid.Children.Add(content);

                // Store reference for updates
                AddGridControl("Row0_Col" + col, content);
            }

            // Row 1: Commentaire
            CreateEditableTextRow(1, "Commentaire", "lalalalalalalalala", totalColumns);

            // Row 2: Type N°Zone - Populate with TC data
            CreateEditableTextRowWithTCData(2, "Type N°Zone", totalColumns,
                (zoneData, colIndex) => zoneData?.ZoneTypeNumber ?? $"ZDA{colIndex:D2}");

            // Row 3: Libellé de zone - Populate with TC data
            CreateEditableTextRowWithTCData(3, "Libellé de zone", totalColumns,
                (zoneData, colIndex) => zoneData?.ZoneLabel ?? $"Zone {colIndex}");

            // Row 4: Point sollicité
            CreateEditableTextRow(4, "Point sollicité", "14", totalColumns);

            // Row 5: Libellé du point
            CreateEditableTextRow(5, "Libellé du point", "   ", totalColumns);

            // Row 6: Fonction(s) SMSI Attendue(s) - Populate with TC data
            CreateEditableFunctionRowWithTCData(6, totalColumns);

            // Row 7: Résultats Non-Correct
            CreateEditableCheckboxRow(7, totalColumns);
        }

        // New method to create text rows with TC data
        private void CreateEditableTextRowWithTCData(int rowIndex, string leftText, int totalColumns,
                                                      Func<ZoneDataForPVRT, int, string> getValueFunc)
        {
            // Left column (non-editable label)
            TextBlock left = new TextBlock
            {
                Text = leftText,
                FontSize = 12,
                VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                TextWrapping = TextWrapping.Wrap
            };
            Grid.SetRow(left, rowIndex);
            Grid.SetColumn(left, 0);
            RemarksGrid.Children.Add(left);

            // Content columns (editable)
            for (int col = 1; col < totalColumns; col++)
            {
                // Get TC data for this column
                var zoneData = _tcZoneData.FirstOrDefault(z => z.ColumnIndex == col);
                string defaultValue = getValueFunc(zoneData, col);

                TextBox textBox = new TextBox
                {
                    Text = defaultValue,
                    FontSize = 12,
                    VerticalAlignment = VerticalAlignment.Center,
                    VerticalContentAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(5, 2, 5, 2),
                    BorderThickness = new Thickness(0),
                    Background = Brushes.Transparent,
                    IsHitTestVisible = true,
                    Focusable = true,
                    ToolTip = "Click to edit",
                    Tag = new { Row = rowIndex, Column = col } // Store position info
                };

                // Add text changed event to update TC data if needed
                textBox.TextChanged += (s, e) => HandleGridTextChange(rowIndex, col, textBox.Text);

                Grid.SetRow(textBox, rowIndex);
                Grid.SetColumn(textBox, col);
                RemarksGrid.Children.Add(textBox);

                // Store reference for updates
                string key = $"Row{rowIndex}_Col{col}";
                AddGridControl(key, textBox);
            }
        }

        // Modified function row with TC data
        private void CreateEditableFunctionRowWithTCData(int rowIndex, int totalColumns)
        {
            // Left column
            TextBlock left = new TextBlock
            {
                Text = "Fonction(s) SMSI Attendue(s)",
                FontSize = 12,
                VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                TextWrapping = TextWrapping.Wrap
            };
            Grid.SetRow(left, rowIndex);
            Grid.SetColumn(left, 0);
            RemarksGrid.Children.Add(left);

            // Content columns with TC data
            for (int col = 1; col < totalColumns; col++)
            {
                StackPanel stackPanel = new StackPanel
                {
                    Orientation = Orientation.Vertical, // Changed to vertical for better layout
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(5, 2, 5, 2),
                    IsHitTestVisible = true
                };

                // Get TC data for this column
                var zoneData = _tcZoneData.FirstOrDefault(z => z.ColumnIndex == col);

                // Create textboxes with TC data
                string zaValue = zoneData?.NZA ?? "01";
                string zcValue = zoneData?.NZC ?? "01";
                string zfValue = zoneData?.NZF ?? "01";

                TextBox zaTextBox = CreateFunctionTextBox($"ZA {zaValue}", "ZA", col, rowIndex);
                TextBox zcTextBox = CreateFunctionTextBox($"ZC {zcValue}", "ZC", col, rowIndex);
                TextBox zfTextBox = CreateFunctionTextBox($"ZF {zfValue}", "ZF", col, rowIndex);

                // Add spacing between items
                stackPanel.Children.Add(zaTextBox);
                stackPanel.Children.Add(new System.Windows.Controls.Border { Height = 2 }); // Spacer
                stackPanel.Children.Add(zcTextBox);
                stackPanel.Children.Add(new System.Windows.Controls.Border { Height = 2 }); // Spacer
                stackPanel.Children.Add(zfTextBox);

                Grid.SetRow(stackPanel, rowIndex);
                Grid.SetColumn(stackPanel, col);
                RemarksGrid.Children.Add(stackPanel);

                // Store references for updates
                AddGridControl($"Row{rowIndex}_Col{col}_ZA", zaTextBox);
                AddGridControl($"Row{rowIndex}_Col{col}_ZC", zcTextBox);
                AddGridControl($"Row{rowIndex}_Col{col}_ZF", zfTextBox);
            }
        }

        private TextBox CreateFunctionTextBox(string text, string type, int column, int row)
        {
            return new TextBox
            {
                Text = text,
                FontSize = 11, // Smaller font for vertical layout
                Width = 60,
                BorderThickness = new Thickness(0),
                Background = Brushes.Transparent,
                IsHitTestVisible = true,
                Focusable = true,
                ToolTip = $"Edit {type} value",
                Tag = new { Type = type, Column = column, Row = row },
                TextAlignment = System.Windows.TextAlignment.Center,
                Margin = new Thickness(0, 1, 0, 1)
            };
        }

        // Helper method to add controls to dictionary
        private void AddGridControl(string key, System.Windows.Controls.Control control)
        {
            if (!_gridControls.ContainsKey(key))
                _gridControls[key] = new List<System.Windows.Controls.Control>();

            _gridControls[key].Add(control);
        }

        // Method to update grid cells with latest TC data
        private void UpdateGridCells()
        {
            if (_isGridUpdating || RemarksGrid == null) return;

            // Get total columns from the grid
            int totalColumns = RemarksGrid.ColumnDefinitions.Count;

            if (totalColumns <= 1) // Only header column exists
            {
                Debug.WriteLine("Grid not properly initialized yet");
                return;
            }

            // Update each column with TC data if available
            for (int colIndex = 1; colIndex < totalColumns; colIndex++)
            {
                // Find TC data for this column (TC data uses 1-based indexing)
                var zoneData = _tcZoneData.FirstOrDefault(z => z.ColumnIndex == colIndex);

                // Update Type N°Zone (Row 2) - only if we have data
                if (zoneData != null)
                {
                    UpdateGridCell(2, colIndex, zoneData.ZoneTypeNumber);
                    UpdateGridCell(3, colIndex, zoneData.ZoneLabel);
                    UpdateFunctionCell(6, colIndex, zoneData);
                }
                // No TC data for this column - leave defaults as is
            }

            Debug.WriteLine($"Grid updated for columns 1-{totalColumns - 1}");
        }

        private void UpdateGridCell(int row, int column, string value)
        {
            string key = $"Row{row}_Col{column}";

            if (_gridControls.ContainsKey(key))
            {
                foreach (var control in _gridControls[key])
                {
                    if (control is TextBox textBox)
                    {
                        // Only update if value is different to avoid unnecessary refreshes
                        if (textBox.Text != value)
                        {
                            textBox.Text = value;
                        }
                    }
                }
            }
        }

        private void UpdateFunctionCell(int row, int column, ZoneDataForPVRT zoneData)
        {
            // Update ZA
            string zaKey = $"Row{row}_Col{column}_ZA";
            if (_gridControls.ContainsKey(zaKey))
            {
                foreach (var control in _gridControls[zaKey])
                {
                    if (control is TextBox textBox)
                    {
                        string newValue = $"ZA {zoneData.NZA}";
                        if (textBox.Text != newValue)
                        {
                            textBox.Text = newValue;
                        }
                    }
                }
            }

            // Update ZC
            string zcKey = $"Row{row}_Col{column}_ZC";
            if (_gridControls.ContainsKey(zcKey))
            {
                foreach (var control in _gridControls[zcKey])
                {
                    if (control is TextBox textBox)
                    {
                        string newValue = $"ZC {zoneData.NZC}";
                        if (textBox.Text != newValue)
                        {
                            textBox.Text = newValue;
                        }
                    }
                }
            }

            // Update ZF
            string zfKey = $"Row{row}_Col{column}_ZF";
            if (_gridControls.ContainsKey(zfKey))
            {
                foreach (var control in _gridControls[zfKey])
                {
                    if (control is TextBox textBox)
                    {
                        string newValue = $"ZF {zoneData.NZF}";
                        if (textBox.Text != newValue)
                        {
                            textBox.Text = newValue;
                        }
                    }
                }
            }
        }

        // Handle grid text changes (if you want two-way binding)
        private void HandleGridTextChange(int row, int column, string newValue)
        {
            if (_isGridUpdating || _tcControl == null) return;

            // You could implement two-way updates here if needed
            Debug.WriteLine($"Grid cell changed: Row {row}, Column {column}, Value: {newValue}");
        }

        // Add a refresh button handler
        private void RefreshTCDataButton_Click(object sender, RoutedEventArgs e)
        {
            UpdateGridFromTCData();

            // Visual feedback
            var button = sender as Button;
            if (button != null)
            {
                button.Content = "✓ Updated";
                button.Foreground = Brushes.Green;

                // Reset after 2 seconds
                Task.Delay(2000).ContinueWith(_ =>
                {
                    Dispatcher.Invoke(() =>
                    {
                        button.Content = "🔄 Update from TC";
                        button.Foreground = Brushes.Black;
                    });
                });
            }
        }

        private void CreateHeaderRow(int zda, int zdm)
        {
            int Total = zda + zdm;
            // First column header
            TextBlock firstHeader = new TextBlock
            {
                Text = "N°",
                FontSize = 12,
                VerticalAlignment = System.Windows.VerticalAlignment.Center,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Center
            };
            Grid.SetRow(firstHeader, 0);
            Grid.SetColumn(firstHeader, 0);
            RemarksGrid.Children.Add(firstHeader);

            // Dynamic column headers
            int colIndex = 1;

            // ZDA headers
            for (int i = 1; i <= Total; i++)
            {
                TextBlock header = new TextBlock
                {
                    Text = $"{i}",
                    FontSize = 12,
                    VerticalAlignment = VerticalAlignment.Center,
                    HorizontalAlignment = System.Windows.HorizontalAlignment.Center
                };
                Grid.SetRow(header, 0);
                Grid.SetColumn(header, colIndex);
                RemarksGrid.Children.Add(header);
                colIndex++;
            }

        }

        private void CreateContentRows(int zda, int zdm)
        {
            int totalColumns = zda + zdm + 1;

            // Row 0: Number (already has headers, now add content)
            for (int col = 1; col < totalColumns; col++)
            {
                TextBox content = new TextBox
                {
                    Text = " ",
                    FontSize = 12,
                    VerticalAlignment = VerticalAlignment.Center,
                    HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                    BorderThickness = new Thickness(0),
                    Background = Brushes.Transparent,
                    TextAlignment = System.Windows.TextAlignment.Center
                };
                Grid.SetRow(content, 0);
                Grid.SetColumn(content, col);
                RemarksGrid.Children.Add(content);
            }

            // Row 1: Commentaire
            CreateEditableTextRow(1, "Commentaire", "lalalalalalalalala", totalColumns);

            // Row 3: Type N°Zone
            CreateEditableTextRow(2, "Type N°Zone", "ZDA 17", totalColumns);

            // Row 4: Élément sollicité
            CreateEditableTextRow(3, "Libellé de zone", "R+1 Local Truc", totalColumns);

            // Row 5: Localisation/Libellé
            CreateEditableTextRow(4, "Point sollicitéé", "14", totalColumns);
            CreateEditableTextRow(5, "Libellé du point", "   ", totalColumns);

            // Row 6: Fonction(s) SMSI Attendue(s)
            CreateEditableFunctionRow(6, totalColumns);



            // Row 8: Résultats Non-Correct
            CreateEditableCheckboxRow(7, totalColumns);
        }
        private List<Participant> LoadParticipants()
        {
            var participants = new List<Participant>();

            try
            {
                string projectDirectory = Directory.GetCurrentDirectory();
                if (string.IsNullOrEmpty(projectDirectory))
                    return participants;

                string filePath = System.IO.Path.Combine(projectDirectory, "Project_Owner.txt");

                if (!File.Exists(filePath))
                    return participants;

                string[] lines = File.ReadAllLines(filePath);
                Participant currentParticipant = null;

                foreach (string line in lines)
                {
                    if (line.StartsWith("Nom: "))
                    {
                        // If we have a previous participant, add it to the list
                        if (currentParticipant != null)
                        {
                            participants.Add(currentParticipant);
                        }
                        currentParticipant = new Participant
                        {
                            Nom = line.Substring(5).Trim() // Remove "Nom: " prefix
                        };
                    }
                    else if (line.StartsWith("Organisme: ") && currentParticipant != null)
                    {
                        currentParticipant.Organisme = line.Substring(11).Trim(); // Remove "Organisme: " prefix
                    }
                    else if (line.StartsWith("Fonction: ") && currentParticipant != null)
                    {
                        currentParticipant.Fonction = line.Substring(10).Trim(); // Remove "Fonction: " prefix
                    }
                    // Skip "Ajouté le:" lines and separator lines
                    else if (line.StartsWith("------------------------------"))
                    {
                        // When we hit a separator, add the current participant if it exists
                        if (currentParticipant != null)
                        {
                            participants.Add(currentParticipant);
                            currentParticipant = null;
                        }
                    }
                }

                // Don't forget to add the last participant if the file doesn't end with a separator
                if (currentParticipant != null)
                {
                    participants.Add(currentParticipant);
                }
            }
            catch (Exception ex)
            {
                // Handle any exceptions (file not found, access denied, etc.)
                Console.WriteLine($"Error loading participants: {ex.Message}");
                // You might want to show a message to the user here
            }

            return participants;
        }

        public class Participant
        {
            public string Nom { get; set; }
            public string Organisme { get; set; }
            public string Fonction { get; set; }
        }
        // Add this class to your existing Participant class section

        public void PopulateParticipantsGrid()
        {
            if (ParticipantsGrid == null) return;

            // Clear existing participant rows (keep header row 0)
            for (int i = ParticipantsGrid.Children.Count - 1; i >= 0; i--)
            {
                var child = ParticipantsGrid.Children[i];
                if (Grid.GetRow(child) > 0)
                {
                    ParticipantsGrid.Children.RemoveAt(i);
                }
            }

            // Clear row definitions except the first one
            while (ParticipantsGrid.RowDefinitions.Count > 1)
            {
                ParticipantsGrid.RowDefinitions.RemoveAt(1);
            }

            // Load participants
            var participants = LoadParticipants();

            // Add rows for each participant
            for (int i = 0; i < participants.Count; i++)
            {
                ParticipantsGrid.RowDefinitions.Add(new RowDefinition() { Height = GridLength.Auto });
                AddParticipantRow(i + 1, participants[i]);
            }
        }

        private void AddParticipantRow(int rowIndex, Participant participant)
        {
            // Nom
            TextBlock nomTextBlock = new TextBlock
            {
                Text = participant.Nom,
                FontSize = 12,
                FontWeight = FontWeights.SemiBold,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(0, 5, 0, 0)
            };
            Grid.SetRow(nomTextBlock, rowIndex);
            Grid.SetColumn(nomTextBlock, 0);
            ParticipantsGrid.Children.Add(nomTextBlock);

            // Organisme
            TextBlock organismeTextBlock = new TextBlock
            {
                Text = participant.Organisme,
                FontSize = 12,
                FontWeight = FontWeights.SemiBold,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(0, 5, 0, 0)
            };
            Grid.SetRow(organismeTextBlock, rowIndex);
            Grid.SetColumn(organismeTextBlock, 1);
            ParticipantsGrid.Children.Add(organismeTextBlock);

            // Fonction
            TextBlock fonctionTextBlock = new TextBlock
            {
                Text = participant.Fonction,
                FontWeight = FontWeights.SemiBold,
                FontSize = 12,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(0, 5, 0, 0)
            };
            Grid.SetRow(fonctionTextBlock, rowIndex);
            Grid.SetColumn(fonctionTextBlock, 2);
            ParticipantsGrid.Children.Add(fonctionTextBlock);

            // Delete Button
            Button deleteButton = new Button
            {
                Width = 25,
                Height = 25,
                ToolTip = "Delete Participant",
                Background = Brushes.Transparent,
                BorderThickness = new Thickness(0),
                VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                Cursor = Cursors.Hand,
                Tag = rowIndex // Store the row index for deletion
            };

            // Delete button template
            deleteButton.Template = CreateDeleteButtonTemplate();

            // Delete button content (X icon)
            deleteButton.Content = new Viewbox
            {
                Width = 12,
                Height = 12,
                Child = new TextBlock
                {
                    Text = "✕",
                    FontWeight = FontWeights.Bold,
                    Foreground = Brushes.Gray,
                    FontSize = 14
                }
            };

            deleteButton.Click += DeleteParticipantButton_Click;
            Grid.SetRow(deleteButton, rowIndex);
            Grid.SetColumn(deleteButton, 3);
            ParticipantsGrid.Children.Add(deleteButton);
        }

        private ControlTemplate CreateDeleteButtonTemplate()
        {
            var factory = new FrameworkElementFactory(typeof(System.Windows.Controls.Border));
            factory.SetValue(System.Windows.Controls.Border.BackgroundProperty, new TemplateBindingExtension(Button.BackgroundProperty));
            factory.SetValue(System.Windows.Controls.Border.CornerRadiusProperty, new CornerRadius(12));
            factory.SetValue(System.Windows.Controls.Border.BorderThicknessProperty, new Thickness(0));

            var contentFactory = new FrameworkElementFactory(typeof(ContentPresenter));
            contentFactory.SetValue(ContentPresenter.HorizontalAlignmentProperty, System.Windows.HorizontalAlignment.Center);
            contentFactory.SetValue(ContentPresenter.VerticalAlignmentProperty, VerticalAlignment.Center);

            factory.AppendChild(contentFactory);

            var template = new ControlTemplate(typeof(Button));
            template.VisualTree = factory;

            // Triggers for hover and pressed states
            var trigger1 = new Trigger
            {
                Property = Button.IsMouseOverProperty,
                Value = true
            };
            trigger1.Setters.Add(new Setter(Button.BackgroundProperty, Brushes.LightGray));
            template.Triggers.Add(trigger1);

            var trigger2 = new Trigger
            {
                Property = Button.IsPressedProperty,
                Value = true
            };
            trigger2.Setters.Add(new Setter(Button.BackgroundProperty, Brushes.DarkGray));
            template.Triggers.Add(trigger2);

            return template;
        }

        private void DeleteParticipantButton_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button deleteButton && deleteButton.Tag is int rowIndex)
            {
                // Get the participant data from the row before removing it
                string nomToDelete = "";
                string organismeToDelete = "";
                string fonctionToDelete = "";

                // Extract participant data from the row
                foreach (UIElement child in ParticipantsGrid.Children)
                {
                    if (Grid.GetRow(child) == rowIndex)
                    {
                        if (child is TextBlock textBlock)
                        {
                            int column = Grid.GetColumn(textBlock);
                            switch (column)
                            {
                                case 0: // Nom column
                                    nomToDelete = textBlock.Text;
                                    break;
                                case 1: // Organisme column
                                    organismeToDelete = textBlock.Text;
                                    break;
                                case 2: // Fonction column
                                    fonctionToDelete = textBlock.Text;
                                    break;
                            }
                        }
                    }
                }

                // Remove all elements in the specified row
                for (int i = ParticipantsGrid.Children.Count - 1; i >= 0; i--)
                {
                    var child = ParticipantsGrid.Children[i];
                    if (Grid.GetRow(child) == rowIndex)
                    {
                        ParticipantsGrid.Children.RemoveAt(i);
                    }
                }

                // Remove the row definition
                if (rowIndex < ParticipantsGrid.RowDefinitions.Count)
                {
                    ParticipantsGrid.RowDefinitions.RemoveAt(rowIndex);
                }

                // Update row indices for remaining rows
                for (int i = 0; i < ParticipantsGrid.Children.Count; i++)
                {
                    var child = ParticipantsGrid.Children[i];
                    int currentRow = Grid.GetRow(child);
                    if (currentRow > rowIndex)
                    {
                        Grid.SetRow(child, currentRow - 1);
                    }
                }

                // Update tag (row index) for remaining delete buttons
                foreach (UIElement child in ParticipantsGrid.Children)
                {
                    if (child is Button button && button.Tag is int tagRowIndex && tagRowIndex > rowIndex)
                    {
                        button.Tag = tagRowIndex - 1;
                    }
                }

                // Remove from file
                if (!string.IsNullOrEmpty(nomToDelete))
                {
                    DeleteParticipantFromFile(nomToDelete, organismeToDelete, fonctionToDelete);
                }
            }
        }
        private void DeleteParticipantFromFile(string nom, string organisme, string fonction)
        {
            try
            {
                string projectDirectory = Directory.GetCurrentDirectory();
                if (string.IsNullOrEmpty(projectDirectory))
                    return;

                string filePath = System.IO.Path.Combine(projectDirectory, "Project_Owner.txt");

                if (!File.Exists(filePath))
                    return;

                // Read all lines from the file
                string[] lines = File.ReadAllLines(filePath);
                var updatedLines = new List<string>();
                bool skipBlock = false;
                bool inTargetBlock = false;

                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i];

                    if (line.StartsWith("Nom: ") && line.Substring(5).Trim() == nom)
                    {
                        // Check if this is the exact participant to delete
                        // We need to verify organisme and fonction from subsequent lines
                        bool isExactMatch = true;

                        // Check next lines for organisme and fonction
                        for (int j = 1; j <= 2; j++)
                        {
                            if (i + j < lines.Length)
                            {
                                string nextLine = lines[i + j];
                                if (nextLine.StartsWith("Organisme: ") &&
                                    nextLine.Substring(11).Trim() != organisme)
                                {
                                    isExactMatch = false;
                                }
                                else if (nextLine.StartsWith("Fonction: ") &&
                                         nextLine.Substring(10).Trim() != fonction)
                                {
                                    isExactMatch = false;
                                }
                            }
                        }

                        if (isExactMatch)
                        {
                            skipBlock = true;
                            inTargetBlock = true;
                            continue; // Skip the "Nom: " line
                        }
                    }

                    if (skipBlock)
                    {
                        // Skip all lines until we hit the separator
                        if (line.StartsWith("------------------------------"))
                        {
                            skipBlock = false;
                            inTargetBlock = false;
                        }
                        continue;
                    }

                    // Add the line if we're not skipping
                    updatedLines.Add(line);
                }

                // Write the updated content back to the file
                File.WriteAllLines(filePath, updatedLines);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error deleting participant from file: {ex.Message}");
                // You might want to show an error message to the user
                MessageBox.Show($"Error deleting participant from file: {ex.Message}",
                                "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void CreateEditableTextRow(int rowIndex, string leftText, string defaultContent, int totalColumns)
        {
            // Left column (non-editable label)
            TextBlock left = new TextBlock
            {
                Text = leftText,
                FontSize = 12,
                VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                TextWrapping = TextWrapping.Wrap
            };
            Grid.SetRow(left, rowIndex);
            Grid.SetColumn(left, 0);
            RemarksGrid.Children.Add(left);

            // Content columns (editable)
            for (int col = 1; col < totalColumns; col++)
            {
                TextBox textBox = new TextBox
                {
                    Text = defaultContent,
                    FontSize = 12,
                    VerticalAlignment = VerticalAlignment.Center,
                    VerticalContentAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(5, 2, 5, 2),
                    BorderThickness = new Thickness(0),
                    Background = Brushes.Transparent, // Transparent background
                    IsHitTestVisible = true,
                    Focusable = true,
                    ToolTip = "Click to edit"
                };


                Grid.SetRow(textBox, rowIndex);
                Grid.SetColumn(textBox, col);
                RemarksGrid.Children.Add(textBox);
            }
        }

        private void CreateEditableFunctionRow(int rowIndex, int totalColumns)
        {
            // Left column
            TextBlock left = new TextBlock
            {
                Text = "Fonction(s) SMSI Attendue(s)",
                FontSize = 12,
                VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                TextWrapping = TextWrapping.Wrap
            };
            Grid.SetRow(left, rowIndex);
            Grid.SetColumn(left, 0);
            RemarksGrid.Children.Add(left);

            // Content columns
            for (int col = 1; col < totalColumns; col++)
            {
                StackPanel stackPanel = new StackPanel
                {
                    Orientation = Orientation.Horizontal,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(5, 2, 5, 2),
                    IsHitTestVisible = true // Enable hit testing for the panel
                };

                TextBox zcTextBox = new TextBox
                {
                    Text = "ZC 01",
                    FontSize = 12,
                    Width = 60,
                    BorderThickness = new Thickness(0),

                    Background = Brushes.Transparent,
                    IsHitTestVisible = true,
                    Focusable = true,
                    ToolTip = "Edit ZC value"
                };

                TextBox zaTextBox = new TextBox
                {
                    Text = "ZA 01",
                    FontSize = 12,
                    Width = 60,
                    Margin = new Thickness(10, 0, 0, 0),
                    BorderThickness = new Thickness(0),

                    Background = Brushes.Transparent,
                    IsHitTestVisible = true,
                    Focusable = true,
                    ToolTip = "Edit ZA value"
                };

                stackPanel.Children.Add(zcTextBox);
                stackPanel.Children.Add(zaTextBox);

                Grid.SetRow(stackPanel, rowIndex);
                Grid.SetColumn(stackPanel, col);
                RemarksGrid.Children.Add(stackPanel);
            }
        }

        private void CreateEditableCheckboxRow(int rowIndex, int totalColumns)
        {
            string leftText = rowIndex == 6 ? "Résultats Correct" : "Résultats Non-Correct";

            // Left column
            TextBlock left = new TextBlock
            {
                Text = leftText,
                FontSize = 12,
                VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                TextWrapping = TextWrapping.Wrap
            };
            Grid.SetRow(left, rowIndex);
            Grid.SetColumn(left, 0);
            RemarksGrid.Children.Add(left);

            // Content columns
            for (int col = 1; col < totalColumns; col++)
            {
                StackPanel stackPanel = new StackPanel
                {
                    Orientation = Orientation.Horizontal,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(10, 5, 10, 5),
                    IsHitTestVisible = true
                };

                System.Windows.Controls.CheckBox checkBox1 = new System.Windows.Controls.CheckBox
                {
                    Style = (System.Windows.Style)FindResource("RedCheckBoxStyle"),
                    IsChecked = col == 1, // Check first column only
                    Margin = new Thickness(0, 0, 20, 0),
                    ToolTip = "Check/Uncheck result",
                    Cursor = Cursors.Hand,
                    IsHitTestVisible = true,
                    Focusable = true
                };



                stackPanel.Children.Add(checkBox1);


                Grid.SetRow(stackPanel, rowIndex);
                Grid.SetColumn(stackPanel, col);
                RemarksGrid.Children.Add(stackPanel);
            }
        }

        private void CreateGridBorders(int totalColumns)
        {
            // Create horizontal borders for each row (place them BEHIND the content)
            for (int row = 0; row < RemarksGrid.RowDefinitions.Count; row++)
            {
                System.Windows.Shapes.Rectangle border = new System.Windows.Shapes.Rectangle
                {
                    Fill = Brushes.Transparent,
                    Stroke = new SolidColorBrush(Colors.LightGray),
                    StrokeThickness = 0.5,
                    IsHitTestVisible = false // This is crucial - prevents blocking interactions
                };
                Grid.SetRow(border, row);
                Grid.SetColumnSpan(border, totalColumns);
                Panel.SetZIndex(border, -1); // Place behind other elements
                RemarksGrid.Children.Add(border);
            }

            // Create vertical separator after first column
            System.Windows.Shapes.Rectangle verticalSeparator = new System.Windows.Shapes.Rectangle
            {
                Fill = Brushes.Transparent,
                Stroke = new SolidColorBrush(Colors.LightGray),
                StrokeThickness = 0.5,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Right,
                Width = 1,
                IsHitTestVisible = false // Prevent blocking
            };
            Grid.SetRowSpan(verticalSeparator, RemarksGrid.RowDefinitions.Count);
            Grid.SetColumn(verticalSeparator, 0);
            Panel.SetZIndex(verticalSeparator, -1);
            RemarksGrid.Children.Add(verticalSeparator);

            // Add vertical separators between all columns
            for (int col = 1; col < totalColumns; col++)
            {
                System.Windows.Shapes.Rectangle verticalSep = new System.Windows.Shapes.Rectangle
                {
                    Fill = Brushes.Transparent,
                    Stroke = new SolidColorBrush(Colors.LightGray),
                    StrokeThickness = 0.5,
                    HorizontalAlignment = System.Windows.HorizontalAlignment.Right,
                    Width = 1,
                    IsHitTestVisible = false // Prevent blocking
                };
                Grid.SetRowSpan(verticalSep, RemarksGrid.RowDefinitions.Count);
                Grid.SetColumn(verticalSep, col);
                Panel.SetZIndex(verticalSep, -1);
                RemarksGrid.Children.Add(verticalSep);
            }
        }
        // Method to get all data from the grid for saving
        public Dictionary<string, List<string>> GetRemarksData()
        {
            var data = new Dictionary<string, List<string>>();
            int totalColumns = RemarksGrid.ColumnDefinitions.Count;

            for (int row = 0; row < RemarksGrid.RowDefinitions.Count; row++)
            {
                var rowData = new List<string>();
                for (int col = 1; col < totalColumns; col++) // Start from col 1 to skip header column
                {
                    var element = GetChildAtPosition(row, col);
                    if (element != null)
                    {
                        rowData.Add(GetContentFromElement(element));
                    }
                }
                data[$"Row_{row}"] = rowData;
            }

            return data;
        }

        private UIElement GetChildAtPosition(int row, int col)
        {
            foreach (UIElement child in RemarksGrid.Children)
            {
                if (Grid.GetRow(child) == row && Grid.GetColumn(child) == col)
                {
                    return child;
                }
            }
            return null;
        }
        private Dictionary<string, string> ParseProjectDetails()
        {
            var details = new Dictionary<string, string>();
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string detailsDirectory = System.IO.Path.Combine(projectDirectory, "ProjectDetails");
                var projectFiles = Directory.GetFiles(detailsDirectory, "Project_details.txt")
                                          .OrderByDescending(f => new FileInfo(f).LastWriteTime)
                                          .ToList();

                if (projectFiles.Any())
                {
                    foreach (var line in File.ReadAllLines(projectFiles.First()))
                    {
                        var parts = line.Split(new[] { ':' }, 2);
                        if (parts.Length == 2)
                        {
                            string key = parts[0].Trim();
                            string value = parts[1].Trim();
                            details[key] = value; // Store exactly as found in file
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error parsing project details: {ex.Message}");
            }
            return details;
        }
        private Dictionary<string, string> ParseCCFDetails()
        {
            var details = new Dictionary<string, string>();
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;

                var projectFiles = Directory.GetFiles(projectDirectory, "CCF_details.txt")
                                          .OrderByDescending(f => new FileInfo(f).LastWriteTime)
                                          .ToList();

                if (projectFiles.Any())
                {
                    foreach (var line in File.ReadAllLines(projectFiles.First()))
                    {
                        string trimmed = line.Trim();

                        if (string.IsNullOrWhiteSpace(trimmed))
                            continue;

                        // Handle section headers
                        if (trimmed.StartsWith("===") && trimmed.EndsWith("==="))
                        {
                            string sectionName = trimmed.Trim('=').Trim();
                            details[$"[Section] {sectionName}"] = "";
                        }
                        else
                        {
                            // Handle key-value pairs
                            var parts = trimmed.Split(new[] { ':' }, 2);
                            if (parts.Length == 2)
                            {
                                string key = parts[0].Trim();
                                string value = parts[1].Trim();
                                details[key] = value;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error parsing project details: {ex.Message}");
            }
            return details;
        }
        private void ReplaceCategoryAndTypeCheckboxes(WordprocessingDocument doc, Dictionary<string, string> ccfDetails)
        {
            // Get category and type from CCF details
            if (!ccfDetails.TryGetValue("Category", out string selectedCategory))
            {
                selectedCategory = "A"; // Default fallback
            }

            if (!ccfDetails.TryGetValue("Zone Type", out string selectedType))
            {
                selectedType = "1"; // Default fallback
            }

            // Normalize the values
            selectedCategory = selectedCategory.Trim().ToUpper();
            selectedType = selectedType.Trim().ToLower();

            // Debug output to verify values
            Console.WriteLine($"Selected Category: '{selectedCategory}'");
            Console.WriteLine($"Selected Type: '{selectedType}'");

            // Replace Category checkboxes (A, B, C, D, E) - WITH SPACES
            ReplaceCategoryCheckbox(doc, "CategoryA", " A", selectedCategory);
            ReplaceCategoryCheckbox(doc, "CategoryB", " B", selectedCategory);
            ReplaceCategoryCheckbox(doc, "CategoryC", " C", selectedCategory);
            ReplaceCategoryCheckbox(doc, "CategoryD", " D", selectedCategory);
            ReplaceCategoryCheckbox(doc, "CategoryE", " E", selectedCategory);

            // Replace Type checkboxes (1, 2a, 2b, 3, 4) - WITH SPACES
            ReplaceTypeCheckbox(doc, "Type1", " 1", selectedType);
            ReplaceTypeCheckbox(doc, "Type2a", " 2a", selectedType);
            ReplaceTypeCheckbox(doc, "Type2b", " 2b", selectedType);
            ReplaceTypeCheckbox(doc, "Type3", " 3", selectedType);
            ReplaceTypeCheckbox(doc, "Type4", " 4", selectedType);
        }

        private void ReplaceCategoryCheckbox(WordprocessingDocument doc, string placeholder, string categoryWithSpace, string selectedCategory)
        {
            // Compare without the space for the logic, but keep space for display
            string categoryWithoutSpace = categoryWithSpace.Trim().ToUpper();
            string selectedCategoryNormalized = selectedCategory.Trim().ToUpper();

            bool isChecked = (categoryWithoutSpace == selectedCategoryNormalized);
            string label = categoryWithSpace; // This includes the space
            Console.WriteLine($"Category {categoryWithoutSpace}: isChecked = {isChecked} (comparing '{categoryWithoutSpace}' with '{selectedCategoryNormalized}')");
            ReplaceSingleCheckbox(doc, placeholder, isChecked, label);
        }

        private void ReplaceTypeCheckbox(WordprocessingDocument doc, string placeholder, string typeWithSpace, string selectedType)
        {
            // Compare without the space for the logic, but keep space for display
            string typeWithoutSpace = typeWithSpace.Trim().ToLower();
            string selectedTypeNormalized = selectedType.Trim().ToLower();

            bool isChecked = (typeWithoutSpace == selectedTypeNormalized);
            string label = typeWithSpace; // This includes the space
            Console.WriteLine($"Type {typeWithoutSpace}: isChecked = {isChecked} (comparing '{typeWithoutSpace}' with '{selectedTypeNormalized}')");
            ReplaceSingleCheckbox(doc, placeholder, isChecked, label);
        }

        private void ReplaceSingleCheckbox(WordprocessingDocument doc, string placeholder, bool isChecked, string label)
        {
            string symbol = isChecked ? "☑" : "☐";

            var body = doc.MainDocumentPart.Document.Body;

            // Find all paragraphs containing the placeholder
            var paragraphs = body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>()
                                 .Where(p => p.InnerText.Contains(placeholder));

            foreach (var p in paragraphs)
            {
                // Find the specific run that contains the placeholder
                var runs = p.Descendants<DocumentFormat.OpenXml.Wordprocessing.Run>()
                            .Where(r => r.InnerText.Contains(placeholder))
                            .ToList();

                foreach (var run in runs)
                {
                    // Clear the existing run content
                    run.RemoveAllChildren();

                    // Create symbol text with symbol font
                    var symbolText = new DocumentFormat.OpenXml.Wordprocessing.Text(symbol)
                    {
                        Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve
                    };

                    // Create label text with regular font
                    var labelText = new DocumentFormat.OpenXml.Wordprocessing.Text(label)
                    {
                        Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve
                    };

                    // Apply symbol font properties to the symbol
                    var symbolRunProps = new DocumentFormat.OpenXml.Wordprocessing.RunProperties(
                        new DocumentFormat.OpenXml.Wordprocessing.RunFonts()
                        {
                            Ascii = "Segoe UI Symbol",
                            HighAnsi = "Segoe UI Symbol",
                            ComplexScript = "Segoe UI Symbol"
                        },
                        new DocumentFormat.OpenXml.Wordprocessing.FontSize() { Val = "24" }
                    );

                    // Apply regular font properties to the label
                    var labelRunProps = new DocumentFormat.OpenXml.Wordprocessing.RunProperties(
                        new DocumentFormat.OpenXml.Wordprocessing.RunFonts()
                        {
                            Ascii = "Arial",
                            HighAnsi = "Arial",
                            ComplexScript = "Arial"
                        },
                        new DocumentFormat.OpenXml.Wordprocessing.FontSize() { Val = "20" },
                        new DocumentFormat.OpenXml.Wordprocessing.Bold()
                    );

                    // Create two separate runs for symbol and label to maintain proper formatting
                    var symbolRun = new DocumentFormat.OpenXml.Wordprocessing.Run(symbolRunProps);
                    symbolRun.Append(symbolText);

                    var labelRun = new DocumentFormat.OpenXml.Wordprocessing.Run(labelRunProps);
                    labelRun.Append(labelText);

                    // Replace the original run with our two new runs
                    run.Parent.InsertAfter(symbolRun, run);
                    run.Parent.InsertAfter(labelRun, symbolRun);
                    run.Remove();
                }
            }
        }
        private void ReplaceTextInEntireDocument(WordprocessingDocument doc, string searchText, string replacementText)
        {
            // Replace in main document body
            var body = doc.MainDocumentPart.Document.Body;
            bool bodyChanged = ReplaceTextInElement(body, searchText, replacementText);

            if (bodyChanged)
            {
                doc.MainDocumentPart.Document.Save();
            }

            // Replace in headers
            foreach (var headerPart in doc.MainDocumentPart.HeaderParts)
            {
                var header = headerPart.Header;
                bool headerChanged = ReplaceTextInElement(header, searchText, replacementText);

                if (headerChanged)
                {
                    headerPart.Header.Save();
                }
            }

            // Replace in footers
            foreach (var footerPart in doc.MainDocumentPart.FooterParts)
            {
                var footer = footerPart.Footer;
                bool footerChanged = ReplaceTextInElement(footer, searchText, replacementText);

                if (footerChanged)
                {
                    footerPart.Footer.Save();
                }
            }
        }
        private bool ReplaceTextInElement(OpenXmlElement element, string searchText, string replacementText)
        {
            bool changed = false;

            foreach (var textElement in element.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>())
            {
                if (textElement.Text.Contains(searchText))
                {
                    textElement.Text = textElement.Text.Replace(searchText, replacementText);
                    changed = true;
                }
            }

            return changed;
        }

        private void CreatePVRTButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Mouse.OverrideCursor = Cursors.Wait;

                // Get the current project directory (for template search)
                string projectDirectory = Directory.GetCurrentDirectory();

                // Search for the PVRT file with the specific pattern
                string searchPattern = "PVRT SSI-A-*-*-*-IND.A.docx";
                string[] foundFiles = Directory.GetFiles(projectDirectory, searchPattern, SearchOption.AllDirectories);

                if (foundFiles.Length == 0)
                {
                    MessageBox.Show("PVRT document not found. Please ensure the file exists with the format: 'PVRT SSI-A-NOM DU SITE-VILLE-DATE-IND.A.docx'",
                                  "File Not Found", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Get the first matching file (template)
                string pvrtTemplatePath = foundFiles[0];
                var details = ParseProjectDetails();
                var ccfdetails = ParseCCFDetails();

                // Get the required values for the new filename with proper fallbacks
                if (!details.TryGetValue("Project Name", out string projectName))
                {
                    projectName = "UNKNOWN_PROJECT"; // Default value
                }

                // FIXED: Use correct key name "ProjectCity" instead of "ProjectCity"
                if (!details.TryGetValue("ProjectCity", out string projectCity))
                {
                    // Try alternative key names
                    if (!details.TryGetValue("ProjectCity", out projectCity))
                    {
                        projectCity = "UNKNOWN_CITY"; // Default value instead of error
                        Debug.WriteLine("ProjectCity not found in details, using default");
                    }
                }

                // Get current date and selected index
                string currentDate = DateTime.Now.ToString("dd-MM-yyyy");
                string selectedIndex = _indexComboBox.SelectedItem?.ToString() ?? "A";

                // Clean up the selected index
                if (selectedIndex.Contains(":"))
                {
                    selectedIndex = selectedIndex.Split(':').Last().Trim();
                }

                if (selectedIndex.StartsWith("Indice "))
                {
                    selectedIndex = selectedIndex.Substring(7);
                }

                // Use project path from database (Affairs folder)
                string affairsPathBtn = ProjectPathHelper.GetProjectAffairsPath();
                if (string.IsNullOrWhiteSpace(affairsPathBtn))
                {
                    MessageBox.Show("Aucun chemin de projet (Affaires) enregistré. Créez d'abord le dossier projet via Paramètres > Répertoire (Modèle).",
                        "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
                string pvrtFolderPath = ProjectPathHelper.GetPVRTDocumentsFolder(affairsPathBtn);
                if (string.IsNullOrWhiteSpace(pvrtFolderPath))
                {
                    MessageBox.Show("Impossible de déterminer le dossier PVRT.", "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
                Directory.CreateDirectory(pvrtFolderPath);

                // Generate filename
                string baseFileName = $"PVRT SSI-A-{projectName}-{projectCity}-{currentDate}-IND.{selectedIndex}";
                string newFileName = $"{baseFileName}.docx";
                string newFilePath = System.IO.Path.Combine(pvrtFolderPath, newFileName);

                // Handle duplicates
                int counter = 1;
                while (File.Exists(newFilePath))
                {
                    newFileName = $"{baseFileName} ({counter}).docx";
                    newFilePath = System.IO.Path.Combine(pvrtFolderPath, newFileName);
                    counter++;
                }

                // Copy template
                File.Copy(pvrtTemplatePath, newFilePath, false);

                // Process document
                using (WordprocessingDocument doc = WordprocessingDocument.Open(newFilePath, true))
                {
                    if (doc.MainDocumentPart == null)
                    {
                        MessageBox.Show("The PVRT document is corrupted - MainDocumentPart is missing", "Error",
                                      MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }

                    Body body = doc.MainDocumentPart.Document.Body;
                    if (body == null)
                    {
                        MessageBox.Show("The PVRT document is corrupted - Body is missing", "Error",
                                      MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }

                    // FIXED: Consistent error handling for all TryGetValue calls
                    string projectComplement = GetSafeValue(details, "Complement", " ");
                    string projectRue = GetSafeValue(details, "Rue", " ");
                    string projectPC = GetSafeValue(details, "ProjectPostalCode", " ");
                    string ownerComplement = GetSafeValue(details, "OwnerComplement", " ");
                    string ownerRue = GetSafeValue(details, "OwnerRue", " ");
                    string filenumber = GetSafeValue(details, "FileNumber", " ");
                    string ownerName = GetSafeValue(details, "OwnerName", " ");
                    string ownerCity = GetSafeValue(details, "OwnerCity", " ");
                    string ownerPC = GetSafeValue(details, "OwnerPostalCode", " ");
                    string work = GetSafeValue(details, "Work", " ");
                    string clientName = GetSafeValue(details, "ClientName", " ");

                    // Perform text replacements with safe values
                    ReplaceTextInEntireDocument(doc, "ProjectComplement", projectComplement);
                    ReplaceTextInEntireDocument(doc, "ProjectRue", projectRue);
                    ReplaceTextInEntireDocument(doc, "ProjectName", projectName ?? " ");
                    ReplaceTextInEntireDocument(doc, "ProjectCity", projectCity ?? " ");
                    ReplaceTextInEntireDocument(doc, "ProjectPC", projectPC);
                    ReplaceTextInEntireDocument(doc, "OwnerComplement", ownerComplement);
                    ReplaceTextInEntireDocument(doc, "OwnerRue", ownerRue);
                    ReplaceTextInEntireDocument(doc, "FileNumber", filenumber);
                    ReplaceTextInEntireDocument(doc, "OwnerName", ownerName);
                    ReplaceTextInEntireDocument(doc, "OwnerCity", ownerCity);
                    ReplaceTextInEntireDocument(doc, "OwnerPC", ownerPC);
                    ReplaceTextInEntireDocument(doc, "ProjectDesignation", work);
                    ReplaceTextInAllHeaders(doc, "ClientName", clientName);
                    ReplaceTextInAllHeaders(doc, "FileNumber", "Dossier N°" + filenumber);
                    ReplaceTextInEntireDocument(doc, "Selected", selectedIndex);

                    // Handle user name
                    string selectedUserName = UserCombobox.SelectedItem?.ToString();
                    string selectedDescriptionDate = DescriptionDatePicker.SelectedDate?.ToString("dd/MM/yyyy");
                    string selectedSDMSDate = SDMSDatePicker.SelectedDate?.ToString("dd/MM/yyyy");
                    ReplaceTextInEntireDocument(doc, "DocumentDate", selectedDescriptionDate);
                    ReplaceTextInEntireDocument(doc, "DescriptiveText", DescriptionTextBox.Text);
                    ReplaceTextInEntireDocument(doc, "SDMSTEXT", SDMSTextBox.Text);
                    ReplaceTextInEntireDocument(doc, "SDMSDate", selectedSDMSDate);
                    ReplaceTextInEntireDocument(doc, "SecurityText", SecurityTextBox.Text);
                    ReplaceTextInEntireDocument(doc, "ControlText", ControlTextBox.Text);

                    if (string.IsNullOrEmpty(selectedUserName))
                    {
                        selectedUserName = UserCombobox.Text;
                    }
                    if (!string.IsNullOrEmpty(selectedUserName))
                    {
                        if (selectedUserName.Contains(":"))
                        {
                            selectedUserName = selectedUserName.Split(':').Last().Trim();
                        }
                        ReplaceTextInEntireDocument(doc, "NameOfUser", selectedUserName);
                    }
                    else
                    {
                        ReplaceTextInEntireDocument(doc, "NameOfUser", " ");
                    }

                    // Handle visit date
                    string visitDate = DatePicker2.Text.Trim();
                    if (!string.IsNullOrEmpty(visitDate) && visitDate != "dd/mm/yyyy")
                    {
                        ReplaceTextInEntireDocument(doc, "DateOfVisit", visitDate);
                    }
                    else
                    {
                        ReplaceTextInEntireDocument(doc, "DateOfVisit", " ");
                    }

                    // Today's date
                    string todayDate = DateTime.Now.ToString("dd/MM/yyyy");
                    ReplaceTextInEntireDocument(doc, "TodayDate", todayDate);

                    // FIXED: Safe CCF details handling
                    string ZDA = GetSafeValue(ccfdetails, "ZDA", "0");
                    string ZDM = GetSafeValue(ccfdetails, "ZDM", "0");
                    string ZA = GetSafeValue(ccfdetails, "ZA", "0");
                    string ZC = GetSafeValue(ccfdetails, "ZC", "0");
                    string ZF = GetSafeValue(ccfdetails, "ZF", "0");
                    string CCFIndex = GetSafeValue(ccfdetails, "Selected Index", "A");

                    var lastDocDate = GetLastDocumentDate();
                    string CCFDate = lastDocDate?.ToString("dd/MM/yyyy") ?? "No document found";

                    ReplaceTextInEntireDocument(doc, "CCFIndex", CCFIndex);
                    ReplaceTextInEntireDocument(doc, "YahanpeDateAigi", CCFDate);

                    ReplaceTextInEntireDocument(doc, "ZDANumber", ZDA);
                    ReplaceTextInEntireDocument(doc, "ZDMNumber", ZDM);
                    ReplaceTextInEntireDocument(doc, "ZANumber", ZA);
                    ReplaceTextInEntireDocument(doc, "ZCNumber", ZC);
                    ReplaceTextInEntireDocument(doc, "ZFNumber", ZF);

                    // Handle equipment text boxes
                    ReplaceTextInEntireDocument(doc, "ECSText", ECSTextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "CMSIText", CMSITextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "DCSText", DCSTextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "DCMRText", DCMRTextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "SSSText", SSSTextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "BAASPrText", BAASPrTextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "BAASMaText", BAASMaTextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "EA4Text", EA4TextBox.Text.Trim() ?? "Sans Objet");

                    // Replace checkboxes
                    ReplaceCheckBox(doc, "InstallationCheckBox", InstallationCheckBox.IsChecked == true, " Installation neuve");

                    // FIXED: Safe CCF checkbox handling
                    bool dagsChecked = ccfdetails.ContainsKey("DAGS") && ccfdetails["DAGS"] == "1";
                    bool dvafChecked = ccfdetails.ContainsKey("DVAF") && ccfdetails["DVAF"] == "1";

                    ReplaceCheckBox(doc, "DAGSCheckBox", dagsChecked, " D.A.G.S.(Diffuseurs d'Alarme Générale Séléctive)");
                    ReplaceCheckBox(doc, "DVAFCheckBox", dvafChecked, " D.V.A.F.(Diffuseurs Visuels d'Alarme Feu)");

                    ReplaceCheckBox(doc, "ModificationCheckBox", ModificationCheckBox.IsChecked == true, " Modification");
                    ReplaceCheckBox(doc, "ExtensionCheckBox", ExtensionCheckBox.IsChecked == true, " Extension");
                    ReplaceCheckBox(doc, "CheckBox10", SansRemarqueRadioButton.IsChecked == true, " Sans remarque particulière");
                    ReplaceCheckBox(doc, "CheckBox11", AvecRadioButton.IsChecked == true, " Avec les remarques suivantes");
                    ReplaceCheckBox2(doc, "Fifth", FifthCheckBox.IsChecked == true, " Conventionnel");
                    ReplaceCheckBox2(doc, "Sixth", SixthCheckBox.IsChecked == true, " Adressable");
                    ReplaceCheckBox2(doc, "Seventh", SeventhCheckBox.IsChecked == true, " Conventionnel");
                    ReplaceCheckBox2(doc, "Eight", EightCheckBox.IsChecked == true, " Adressable");
                    ReplaceCheckBox(doc, "FirstCheckbox", FirstCheckBox.IsChecked == true, " Annexe B de la norme NF S61-932 (ed. 07-2025) - Règle d'installation des SMSI");
                    ReplaceCheckBox(doc, "SecondCheckbox", SecondCheckBox.IsChecked == true, " Paragraphe 4.4 de la norme NF S61-970 (ed. février 2013+amendement A1 mai 2017)");
                    ReplaceCheckBox(doc, "ThirdCheckbox", ThirdCheckBox.IsChecked == true, " Création du dossier d'identité (selon répertooire défini au paragraphe 14 de la norme NF61-932)");
                    ReplaceCheckBox(doc, "FourthCheckbox", FourthCheckBox.IsChecked == true, " Mise à jour du dossier d'identité (recueil existant suivant organisation préétablie)");

                    ReplaceCategoryAndTypeCheckboxes(doc, ccfdetails);
                    ReplaceParticipantsTable(doc);
                    ReplaceFunctionEvacuationContent(doc, FunctionEvacuationCheckBox.IsChecked == true);
                    ReplaceFunctionCompartimentageContent(doc, FunctionCompartimentageCheckBox.IsChecked == true);
                    ReplaceFunctionDesenfumageContent(doc, FunctionDesenfumageCheckBox.IsChecked == true);
                    ReplaceFunctionDetectionContent(doc, FunctionDetectionCheckBox.IsChecked == true);
                    ReplaceCorrelationTableWithGridData(doc);
                    // ADD THIS LINE to replace the remarks table
                    ReplaceRemarksTableInDocument(doc);
                    ReplaceControlSourcesContent(doc, ControlSourcesCheckBox.IsChecked == true);
                    ReplaceSystemSecurityContent(doc, SystemSecurityCheckBox.IsChecked == true);
                    ReplaceAudibilityContent(doc, AudibilityCheckBox.IsChecked == true);
                    ReplaceIntelligibilityContent(doc, InteligabilityCheckBox.IsChecked == true);
                    ReplaceFTSSectionContent(doc);

                    doc.MainDocumentPart.Document.Save();
                }

                MessageBox.Show($"PVRT document successfully processed and saved in PVRT folder:\n{newFilePath}", "Success",
                              MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error processing PVRT document: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }
        }
        private void UpdateGridFromTCData()
        {
            if (_tcControl == null || _isGridUpdating) return;

            try
            {
                _isGridUpdating = true;

                // Get updated zone data from TC
                _tcZoneData = _tcControl.GetAllZoneDataForPVRT();

                // ALWAYS get ZDA and ZDM counts from CCF file (the source of truth)
                int zdaCount = GetZDACountFromCCF();
                int zdmCount = GetZDMCountFromCCF();
                int totalColumnsNeeded = zdaCount + zdmCount + 1; // +1 for header column

                Debug.WriteLine($"CCF counts: ZDA={zdaCount}, ZDM={zdmCount} -> {totalColumnsNeeded} total columns needed");

                // Check if we need to create or recreate the grid
                int currentGridColumns = RemarksGrid?.ColumnDefinitions?.Count ?? 0;
                bool needsCreate = (currentGridColumns == 0);
                bool needsRecreate = (currentGridColumns != totalColumnsNeeded);

                if (needsCreate)
                {
                    Debug.WriteLine("Creating initial grid from CCF counts");
                    CreateRemarksGrid(zdaCount, zdmCount);
                }
                else if (needsRecreate)
                {
                    Debug.WriteLine($"Recreating grid: {currentGridColumns} -> {totalColumnsNeeded} columns");
                    CreateRemarksGrid(zdaCount, zdmCount);
                }

                // Only update cells if we have TC data
                if (_tcZoneData.Count > 0)
                {
                    UpdateGridCells();
                    Debug.WriteLine($"Updated grid with {_tcZoneData.Count} zones from TC");
                }
                else
                {
                    Debug.WriteLine("No TC data available, grid created with defaults");
                }

                Debug.WriteLine($"Final grid has {RemarksGrid?.ColumnDefinitions?.Count ?? 0} columns");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error in UpdateGridFromTCData: {ex.Message}");
            }
            finally
            {
                _isGridUpdating = false;
            }
        }
        private void FifthCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            if (SixthCheckBox?.IsChecked == true)
            {
                SixthCheckBox.IsChecked = false;
            }
        }
        private void SystemSecurityCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            if (SubCheckBoxesPanel == null) return; // Prevent null reference
            SubCheckBoxesPanel.Visibility = Visibility.Visible;
            AudibilityCheckBox.IsChecked = true;
            InteligabilityCheckBox.IsChecked = true;
        }

        private void SystemSecurityCheckBox_Unchecked(object sender, RoutedEventArgs e)
        {
            if (SubCheckBoxesPanel == null) return; // Prevent null reference
            SubCheckBoxesPanel.Visibility = Visibility.Collapsed;
            AudibilityCheckBox.IsChecked = false;
            InteligabilityCheckBox.IsChecked = false;
        }


        private void SixthCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            if (FifthCheckBox?.IsChecked == true)
            {
                FifthCheckBox.IsChecked = false;
            }
        }

        private void SeventhCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            if (EightCheckBox?.IsChecked == true)
            {
                EightCheckBox.IsChecked = false;
            }
        }

        private void EightCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            if (SeventhCheckBox?.IsChecked == true)
            {
                SeventhCheckBox.IsChecked = false;
            }
        }
        // ADD THIS HELPER METHOD
        private string GetSafeValue(Dictionary<string, string> dictionary, string key, string defaultValue)
        {
            if (dictionary.TryGetValue(key, out string value) && !string.IsNullOrEmpty(value))
            {
                return value;
            }
            Debug.WriteLine($"Key '{key}' not found in dictionary, using default: '{defaultValue}'");
            return defaultValue;
        }
        private void ReplaceTextInAllHeaders(WordprocessingDocument doc, string searchText, string replacementText)
        {
            foreach (var headerPart in doc.MainDocumentPart.HeaderParts)
            {
                var header = headerPart.Header;
                bool changed = false;

                foreach (var textElement in header.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>())
                {
                    if (textElement.Text.Contains(searchText))
                    {
                        textElement.Text = textElement.Text.Replace(searchText, replacementText);
                        changed = true;
                    }
                }

                if (changed)
                {
                    header.Save();
                }
            }
        }
        private void ReplaceControlSourcesContent(WordprocessingDocument doc, bool isControlSourcesChecked)
        {
            if (!isControlSourcesChecked)
            {
                // Remove the entire section if checkbox is unchecked
                RemoveControlSourcesSection(doc);
                return;
            }

            // Create the formatted content for Control Sources
            var body = doc.MainDocumentPart.Document.Body;

            // Find all paragraphs containing the placeholder
            var paragraphs = body.Descendants<Word.Paragraph>()
                                 .Where(p => p.InnerText.Contains("ControlSources"))
                                 .ToList();

            foreach (var paragraph in paragraphs)
            {
                // Clear the paragraph content
                paragraph.RemoveAllChildren<Word.Run>();

                // Add the formatted content
                AddFormattedControlSourcesContent(paragraph, doc.MainDocumentPart);
            }
        }

        private void RemoveControlSourcesSection(WordprocessingDocument doc)
        {
            var body = doc.MainDocumentPart.Document.Body;

            // Find paragraphs containing the placeholder
            var controlSourcesParagraphs = body.Descendants<Word.Paragraph>()
                                              .Where(p => p.InnerText.Contains("ControlSources"))
                                              .ToList();

            foreach (var paragraph in controlSourcesParagraphs)
            {
                // Remove the entire paragraph containing the placeholder
                paragraph.Remove();
            }
        }

        private void AddFormattedControlSourcesContent(Word.Paragraph paragraph, MainDocumentPart mainPart)
        {
            // Ensure numbering definitions exist
            AddBulletNumbering(mainPart);

            // Heading: "Contrôles des sources énergies électriques" (Heading1 style, font size 14pt)
            var headingPara = new Word.Paragraph(
                new Word.ParagraphProperties(
                    new Word.ParagraphStyleId() { Val = "Heading1" }
                )
            );

            var runProps = new Word.RunProperties(
                new Word.RunFonts() { Ascii = "Arial" },
                new Word.FontSize() { Val = "28" }, // 14pt = 28 half-points
                new Word.Bold()
            );

            var run = new Word.Run(runProps, new Word.Text("Contrôles des sources énergies électriques"));
            // Add line break after heading
            run.Append(new Word.CarriageReturn());
            headingPara.Append(run);

            paragraph.InsertBeforeSelf(headingPara);
            paragraph.Remove(); // Remove placeholder

            // Main bullet points - only add if their corresponding checkbox is checked
            Word.Paragraph lastPara = headingPara;

            // Bullet 1: Essais des sources normales / remplacements
            if (ControlSourcesNormalesCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Essais des sources normales / remplacements (secteur), vérification des remontées de défauts sur les US des AES et du CMSI", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 2: Vérification de la signalisation de défaut
            if (ControlSourcesSignalisationDefautCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Vérification de la signalisation de défaut de la source normale/remplacement, sur l'US", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 3: Essais des sources de sécurité
            if (ControlSourcesSecuriteCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Essais des sources de sécurité (Batteries)", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 4: Vérification de la signalisation de défaut (second occurrence)
            if (ControlSourcesSignalisationSecuriteCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Vérification de la signalisation de défaut de la source normale/remplacement, sur l'US", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 5: En présence de tableau(x) répétiteur(s)
            if (ControlSourcesTableauxRepetiteursCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "En présence de tableau(x) répétiteur(s) d'exploitation sur l'installation", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;

                // Sub-bullets for 5th point - only add if parent checkbox is checked
                if (ControlSourcesSignalisationDefautsCheckBox?.IsChecked == true)
                {
                    var subPara = CreateSubBulletParagraph(mainPart, "Vérification de la signalisation des défauts ci-dessus");
                    lastPara.InsertAfterSelf(subPara);
                    lastPara = subPara;
                }

                if (ControlSourcesDefautLiaisonCMSICheckBox?.IsChecked == true)
                {
                    var subPara = CreateSubBulletParagraph(mainPart, "Vérification du défaut de liaison du CMSI au TRE");
                    lastPara.InsertAfterSelf(subPara);
                    lastPara = subPara;
                }

                if (ControlSourcesDefautAlimentationTRECheckBox?.IsChecked == true)
                {
                    var subPara = CreateSubBulletParagraph(mainPart, "Vérification du défaut d'alimentation du TRE");
                    lastPara.InsertAfterSelf(subPara);
                    lastPara = subPara;
                }
            }

            // Bullet 6: Essais groupe électrogène (GES) ou onduleur de sécurité (AES)
            if (ControlSourcesGESAESCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Essais groupe électrogène (GES) ou onduleur de sécurité (AES), pour alimentation de ventilateurs de désenfumage. (reprise en charge de l'alimentation des installations de sécurité pour le scénario de mise en sécurité, sur absence de la source normale)", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }
        }
        private void ControlSourcesCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            // Show/hide sub-panels based on main checkbox state
            if (ControlSourcesSubPanel != null)
            {
                ControlSourcesSubPanel.Visibility = ControlSourcesCheckBox.IsChecked == true
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }

            if (ControlSourcesTableauxRepetiteursSubPanel != null)
            {
                // Only show tableaux répétiteurs sub-panel if both main and parent checkbox are checked
                bool shouldShow = ControlSourcesCheckBox.IsChecked == true &&
                                 ControlSourcesTableauxRepetiteursCheckBox?.IsChecked == true;
                ControlSourcesTableauxRepetiteursSubPanel.Visibility = shouldShow
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }
        }

        private void ControlSourcesTableauxRepetiteursCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            // Show/hide sub-panel for "En présence de tableau(x) répétiteur(s)"
            if (ControlSourcesTableauxRepetiteursSubPanel != null)
            {
                bool shouldShow = ControlSourcesCheckBox.IsChecked == true &&
                                 ControlSourcesTableauxRepetiteursCheckBox.IsChecked == true;
                ControlSourcesTableauxRepetiteursSubPanel.Visibility = shouldShow
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }
        }

        private void ReplaceSystemSecurityContent(WordprocessingDocument doc, bool isSystemSecurityChecked)
        {
            if (!isSystemSecurityChecked)
            {
                // Remove the entire section if checkbox is unchecked
                RemoveSystemSecuritySection(doc);
                return;
            }

            // Create the formatted content for System Security
            var body = doc.MainDocumentPart.Document.Body;

            // Find all paragraphs containing the placeholder
            var paragraphs = body.Descendants<Word.Paragraph>()
                                 .Where(p => p.InnerText.Contains("SystemSecurity"))
                                 .ToList();

            foreach (var paragraph in paragraphs)
            {
                // Clear the paragraph content
                paragraph.RemoveAllChildren<Word.Run>();

                // Add the formatted content
                AddFormattedSystemSecurityContent(paragraph, doc.MainDocumentPart);
            }
        }

        private void RemoveSystemSecuritySection(WordprocessingDocument doc)
        {
            var body = doc.MainDocumentPart.Document.Body;

            // Find paragraphs containing the placeholder
            var systemSecurityParagraphs = body.Descendants<Word.Paragraph>()
                                              .Where(p => p.InnerText.Contains("SystemSecurity"))
                                              .ToList();

            foreach (var paragraph in systemSecurityParagraphs)
            {
                // Remove the entire paragraph containing the placeholder
                paragraph.Remove();
            }
        }

        private void AddFormattedSystemSecurityContent(Word.Paragraph paragraph, MainDocumentPart mainPart)
        {
            // Heading: "Système de Sonorisation de Sécurité" (Heading1 style, font size 14pt)
            var headingPara = new Word.Paragraph(
                new Word.ParagraphProperties(
                    new Word.ParagraphStyleId() { Val = "Heading1" }
                )
            );

            var runProps = new Word.RunProperties(
                new Word.RunFonts() { Ascii = "Arial" },
                new Word.FontSize() { Val = "28" }, // 14pt = 28 half-points
                new Word.Bold()
            );

            var run = new Word.Run(runProps, new Word.Text("Système de Sonorisation de Sécurité"));
            headingPara.Append(run);

            paragraph.InsertBeforeSelf(headingPara);
            paragraph.Remove(); // Remove placeholder
        }
        private void ReplaceFunctionEvacuationContent(WordprocessingDocument doc, bool isFunctionEvacuationChecked)
        {
            if (!isFunctionEvacuationChecked)
            {
                // Remove the entire section if checkbox is unchecked
                RemoveFunctionEvacuationSection(doc);
                return;
            }

            // Create the formatted content for Function Evacuation
            var body = doc.MainDocumentPart.Document.Body;

            // Find all paragraphs containing the placeholder
            var paragraphs = body.Descendants<Word.Paragraph>()
                                 .Where(p => p.InnerText.Contains("FunctionEvacuation"))
                                 .ToList();

            foreach (var paragraph in paragraphs)
            {
                // Clear the paragraph content
                paragraph.RemoveAllChildren<Word.Run>();

                // Add the formatted content
                AddFormattedFunctionEvacuationContent(paragraph, doc.MainDocumentPart);
            }
        }

        private void RemoveFunctionEvacuationSection(WordprocessingDocument doc)
        {
            var body = doc.MainDocumentPart.Document.Body;

            // Find paragraphs containing the placeholder
            var functionEvacuationParagraphs = body.Descendants<Word.Paragraph>()
                                                  .Where(p => p.InnerText.Contains("FunctionEvacuation"))
                                                  .ToList();

            foreach (var paragraph in functionEvacuationParagraphs)
            {
                // Remove the entire paragraph containing the placeholder
                paragraph.Remove();
            }
        }

        private void AddFormattedFunctionEvacuationContent(Word.Paragraph paragraph, MainDocumentPart mainPart)
        {
            // Ensure numbering definitions exist
            AddBulletNumbering(mainPart);

            // Heading: "1.1 Fonction Evacuation" (Heading2 style, font size 10pt)
            var headingPara = new Word.Paragraph(
                new Word.ParagraphProperties(
                    new Word.ParagraphStyleId() { Val = "Heading2" }
                )
            );

            var runProps = new Word.RunProperties(
                new Word.RunFonts() { Ascii = "Arial" },
                new Word.FontSize() { Val = "20" }, // 10pt = 20 half-points
                new Word.Bold()
            );

            var run = new Word.Run(runProps, new Word.Text("Fonction Evacuation"));
            // Add line break after heading
            run.Append(new Word.CarriageReturn());
            headingPara.Append(run);

            paragraph.InsertBeforeSelf(headingPara);
            paragraph.Remove(); // Remove placeholder

            // Main bullet points - only add if their corresponding checkbox is checked
            Word.Paragraph lastParagraph = headingPara;

            // Bullet 1: Essais de la commande manuelle
            if (EvacuationCommandeManuelleCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Essais de la commande manuelle d'évacuation générale, par zone de diffusion d'alarme", 0);
                lastParagraph.InsertAfterSelf(bulletPara);
                lastParagraph = bulletPara;
            }

            // Bullet 2: Constat du déverrouillage des issues de secours
            if (EvacuationIssuesSecoursCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Constat du déverrouillage des issues de secours (si équipé)", 0);
                lastParagraph.InsertAfterSelf(bulletPara);
                lastParagraph = bulletPara;
            }

            // Bullet 3: Constat des arrêts d'équipements techniques associés
            if (EvacuationArretsEquipementsCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Constat des arrêts d'équipements techniques associés", 0);
                lastParagraph.InsertAfterSelf(bulletPara);
                lastParagraph = bulletPara;

                // Sub-bullets for 3rd point - only add if parent checkbox is checked
                if (EvacuationArretsEclairageCheckBox?.IsChecked == true)
                {
                    var subPara = CreateSubBulletParagraph(mainPart, "Allumage de l'éclairage de sécurité");
                    lastParagraph.InsertAfterSelf(subPara);
                    lastParagraph = subPara;
                }

                if (EvacuationArretsLumiereNormaleCheckBox?.IsChecked == true)
                {
                    var subPara = CreateSubBulletParagraph(mainPart, "Mise en lumière normale des salles plongée dans l'obscurité");
                    lastParagraph.InsertAfterSelf(subPara);
                    lastParagraph = subPara;
                }

                if (EvacuationArretsAudiovisuelCheckBox?.IsChecked == true)
                {
                    var subPara = CreateSubBulletParagraph(mainPart, "Arrêt du programme audiovisuel");
                    lastParagraph.InsertAfterSelf(subPara);
                    lastParagraph = subPara;
                }
            }

            // Bullet 4: Vérification de l'audibilité
            if (EvacuationAudibiliteCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Vérification de l'audibilité, par écoute subjective, du signal sonore d'alarme d'évacuation, sur l'ensemble de l'établissement", 0);
                lastParagraph.InsertAfterSelf(bulletPara);
                lastParagraph = bulletPara;
            }

            // Bullet 5: Vérification de fonctionnement des diffuseurs lumineux
            if (EvacuationDiffuseursLumineuxCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Vérification de fonctionnement des diffuseurs lumineux", 0);
                lastParagraph.InsertAfterSelf(bulletPara);
                lastParagraph = bulletPara;
            }

            // Bullet 6: Essais de défaut liaison
            if (EvacuationDefautLiaisonCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Essais de défaut liaison diffuseurs d'évacuation, vérification du voyant correspondant sur l'UGA", 0);
                lastParagraph.InsertAfterSelf(bulletPara);
                lastParagraph = bulletPara;
            }

            // Bullet 7: Vérifications des retransmissions
            if (EvacuationRetransmissionsCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Vérifications des retransmissions d'informations sur les tableaux répétiteurs du SMSI", 0);
                lastParagraph.InsertAfterSelf(bulletPara);
                lastParagraph = bulletPara;
            }
        }
        private void FunctionEvacuationCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            // Show/hide sub-panels based on main checkbox state
            if (FunctionEvacuationSubPanel != null)
            {
                FunctionEvacuationSubPanel.Visibility = FunctionEvacuationCheckBox.IsChecked == true
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }

            if (EvacuationArretsSubPanel != null)
            {
                EvacuationArretsSubPanel.Visibility = FunctionEvacuationCheckBox.IsChecked == true
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }
        }

        private void EvacuationArretsEquipementsCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            // Show/hide sub-panel for "Constat des arrêts d'équipements techniques associés"
            if (EvacuationArretsSubPanel != null)
            {
                EvacuationArretsSubPanel.Visibility = EvacuationArretsEquipementsCheckBox.IsChecked == true
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }
        }
        private void ReplaceAudibilityContent(WordprocessingDocument doc, bool isAudibilityChecked)
        {
            if (!isAudibilityChecked)
            {
                // Remove the entire section if checkbox is unchecked
                RemoveAudibilitySection(doc);
                return;
            }

            // Create the formatted content for Audibility
            var body = doc.MainDocumentPart.Document.Body;

            // Find all paragraphs containing the placeholder
            var paragraphs = body.Descendants<Word.Paragraph>()
                                 .Where(p => p.InnerText.Contains("Audibility"))
                                 .ToList();

            foreach (var paragraph in paragraphs)
            {
                // Clear the paragraph content
                paragraph.RemoveAllChildren<Word.Run>();

                // Add the formatted content
                AddFormattedAudibilityContent(paragraph, doc.MainDocumentPart);
            }
        }

        private void RemoveAudibilitySection(WordprocessingDocument doc)
        {
            var body = doc.MainDocumentPart.Document.Body;

            // Find paragraphs containing the placeholder
            var audibilityParagraphs = body.Descendants<Word.Paragraph>()
                                          .Where(p => p.InnerText.Contains("Audibility"))
                                          .ToList();

            foreach (var paragraph in audibilityParagraphs)
            {
                // Remove the entire paragraph containing the placeholder
                paragraph.Remove();
            }
        }

        private void AddFormattedAudibilityContent(Word.Paragraph paragraph, MainDocumentPart mainPart)
        {
            // Ensure numbering definitions exist
            AddBulletNumbering(mainPart);

            // Heading: "Audibilité" (Heading2 style, font size 10pt)
            var headingPara = new Word.Paragraph(
                new Word.ParagraphProperties(
                    new Word.ParagraphStyleId() { Val = "Heading2" }
                )
            );

            var runProps = new Word.RunProperties(
                new Word.RunFonts() { Ascii = "Arial" },
                new Word.FontSize() { Val = "20" }, // 10pt = 20 half-points
                new Word.Bold()
            );

            var run = new Word.Run(runProps, new Word.Text("Audibilité"));
            // Add line break after heading
            run.Append(new Word.CarriageReturn());
            headingPara.Append(run);

            paragraph.InsertBeforeSelf(headingPara);
            paragraph.Remove(); // Remove placeholder

            // Single bullet point for Audibility
            string bulletPoint = "Contrôle de l'audibilité du message d'évacuation dans l'ensemble de la zone de couverture du SSS, par écoute subjective hors bruit";

            var bulletPara = CreateBulletParagraph(mainPart, bulletPoint, 0); // Level 0 (➢)
            headingPara.InsertAfterSelf(bulletPara);
        }
        private void ReplaceIntelligibilityContent(WordprocessingDocument doc, bool isIntelligibilityChecked)
        {
            if (!isIntelligibilityChecked)
            {
                // Remove the entire section if checkbox is unchecked
                RemoveIntelligibilitySection(doc);
                return;
            }

            // Create the formatted content for Intelligibility
            var body = doc.MainDocumentPart.Document.Body;

            // Find all paragraphs containing the placeholder
            var paragraphs = body.Descendants<Word.Paragraph>()
                                 .Where(p => p.InnerText.Contains("Intelligeability"))
                                 .ToList();

            foreach (var paragraph in paragraphs)
            {
                // Clear the paragraph content
                paragraph.RemoveAllChildren<Word.Run>();

                // Add the formatted content
                AddFormattedIntelligibilityContent(paragraph, doc.MainDocumentPart);
            }
        }

        private void RemoveIntelligibilitySection(WordprocessingDocument doc)
        {
            var body = doc.MainDocumentPart.Document.Body;

            // Find paragraphs containing the placeholder
            var intelligibilityParagraphs = body.Descendants<Word.Paragraph>()
                                               .Where(p => p.InnerText.Contains("Intelligeability"))
                                               .ToList();

            foreach (var paragraph in intelligibilityParagraphs)
            {
                // Remove the entire paragraph containing the placeholder
                paragraph.Remove();
            }
        }

        private void AddFormattedIntelligibilityContent(Word.Paragraph paragraph, MainDocumentPart mainPart)
        {
            // Ensure numbering definitions exist
            AddBulletNumbering(mainPart);

            // Heading: "Intelligibilité" (Heading2 style, font size 10pt)
            var headingPara = new Word.Paragraph(
                new Word.ParagraphProperties(
                    new Word.ParagraphStyleId() { Val = "Heading2" }
                )
            );

            var runProps = new Word.RunProperties(
                new Word.RunFonts() { Ascii = "Arial" },
                new Word.FontSize() { Val = "20" }, // 10pt = 20 half-points
                new Word.Bold()
            );

            var run = new Word.Run(runProps, new Word.Text("Intelligibilité"));
            // Add line break after heading
            run.Append(new Word.CarriageReturn());
            headingPara.Append(run);

            paragraph.InsertBeforeSelf(headingPara);
            paragraph.Remove(); // Remove placeholder

            // Single bullet point for Intelligibility
            string bulletPoint = "Contrôle de l'intelligibilité du message d'évacuation dans l'ensemble de la zone de couverture du SSS, par écoute subjective hors bruit";

            var bulletPara = CreateBulletParagraph(mainPart, bulletPoint, 0); // Level 0 (➢)
            headingPara.InsertAfterSelf(bulletPara);
        }
        private void ReplaceFunctionCompartimentageContent(WordprocessingDocument doc, bool isFunctionCompartimentageChecked)
        {
            if (!isFunctionCompartimentageChecked)
            {
                // Remove the entire section if checkbox is unchecked
                RemoveFunctionCompartimentageSection(doc);
                return;
            }

            // Create the formatted content for Function Compartimentage
            var body = doc.MainDocumentPart.Document.Body;

            // Find all paragraphs containing the placeholder
            var paragraphs = body.Descendants<Word.Paragraph>()
                                 .Where(p => p.InnerText.Contains("FunctionCompartimentage"))
                                 .ToList();

            foreach (var paragraph in paragraphs)
            {
                // Clear the paragraph content
                paragraph.RemoveAllChildren<Word.Run>();

                // Add the formatted content
                AddFormattedFunctionCompartimentageContent(paragraph, doc.MainDocumentPart);
            }
        }

        private void RemoveFunctionCompartimentageSection(WordprocessingDocument doc)
        {
            var body = doc.MainDocumentPart.Document.Body;

            // Find paragraphs containing the placeholder
            var functionCompartimentageParagraphs = body.Descendants<Word.Paragraph>()
                                                        .Where(p => p.InnerText.Contains("FunctionCompartimentage"))
                                                        .ToList();

            foreach (var paragraph in functionCompartimentageParagraphs)
            {
                // Remove the entire paragraph containing the placeholder
                paragraph.Remove();
            }
        }

        private void AddFormattedFunctionCompartimentageContent(Word.Paragraph paragraph, MainDocumentPart mainPart)
        {
            // Ensure numbering definitions exist
            AddBulletNumbering(mainPart);

            // Heading: "1.2 Fonction Compartimentage" (Heading2 style, font size 10pt)
            var headingPara = new Word.Paragraph(
                new Word.ParagraphProperties(
                    new Word.ParagraphStyleId() { Val = "Heading2" }
                )
            );

            var runProps = new Word.RunProperties(
                new Word.RunFonts() { Ascii = "Arial" },
                new Word.FontSize() { Val = "20" }, // 10pt = 20 half-points
                new Word.Bold()
            );

            var run = new Word.Run(runProps, new Word.Text("Fonction Compartimentage"));
            // Add line break after heading
            run.Append(new Word.CarriageReturn());
            headingPara.Append(run);

            paragraph.InsertBeforeSelf(headingPara);
            paragraph.Remove(); // Remove placeholder

            // Main bullet points - only add if their corresponding checkbox is checked
            Word.Paragraph lastParagraph = headingPara;

            // Bullet 1: Essais de la commande manuelle
            if (CompartimentageCommandeManuelleCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Essais de la commande manuelle, par zone de compartimentage ZC ;", 0);
                lastParagraph.InsertAfterSelf(bulletPara);
                lastParagraph = bulletPara;
            }

            // Bullet 2: Constat des signalisations de position sécurité des DAS
            if (CompartimentageSignalisationSecuriteCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Constat des signalisations de position sécurité des DAS ;", 0);
                lastParagraph.InsertAfterSelf(bulletPara);
                lastParagraph = bulletPara;
            }

            // Bullet 3: Constat des arrêts d'équipements techniques associés
            if (CompartimentageArretsEquipementsCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Constat des arrêts d'équipements techniques associés :", 0);
                lastParagraph.InsertAfterSelf(bulletPara);
                lastParagraph = bulletPara;

                // Sub-bullets for 3rd point - only add if parent checkbox is checked
                if (CompartimentageArretsAscenseursCheckBox?.IsChecked == true)
                {
                    var subPara = CreateSubBulletParagraph(mainPart, "Non-arrêt des ascenseurs ;");
                    lastParagraph.InsertAfterSelf(subPara);
                    lastParagraph = subPara;
                }

                if (CompartimentageArretsVentilationCheckBox?.IsChecked == true)
                {
                    var subPara = CreateSubBulletParagraph(mainPart, "Coupure ventilation de confort ;");
                    lastParagraph.InsertAfterSelf(subPara);
                    lastParagraph = subPara;
                }

                if (CompartimentageArretsAutresCheckBox?.IsChecked == true)
                {
                    var subPara = CreateSubBulletParagraph(mainPart, "Autres (à préciser) ;");
                    lastParagraph.InsertAfterSelf(subPara);
                    lastParagraph = subPara;
                }
            }

            // Bullet 4: Essais de réarmement des DAS
            if (CompartimentageRearmementDASCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Essais de réarmement des DAS (mécanisme ou commande à distance) ;", 0);
                lastParagraph.InsertAfterSelf(bulletPara);
                lastParagraph = bulletPara;
            }

            // Bullet 5: Constat des signalisations de position d'attente et de sécurité
            if (CompartimentageSignalisationAttenteCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Constat des signalisations de position d'attente et de sécurité des DAS ;", 0);
                lastParagraph.InsertAfterSelf(bulletPara);
                lastParagraph = bulletPara;
            }

            // Bullet 6: Vérifications des retransmissions
            if (CompartimentageRetransmissionsCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Vérifications des retransmissions d'informations sur les tableaux répétiteurs du SMSI.", 0);
                lastParagraph.InsertAfterSelf(bulletPara);
                lastParagraph = bulletPara;
            }
        }
        private void FunctionCompartimentageCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            // Show/hide sub-panels based on main checkbox state
            if (FunctionCompartimentageSubPanel != null)
            {
                FunctionCompartimentageSubPanel.Visibility = FunctionCompartimentageCheckBox.IsChecked == true
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }

            if (CompartimentageArretsSubPanel != null)
            {
                // Only show arrets sub-panel if both main and parent checkbox are checked
                bool shouldShow = FunctionCompartimentageCheckBox.IsChecked == true &&
                                 CompartimentageArretsEquipementsCheckBox?.IsChecked == true;
                CompartimentageArretsSubPanel.Visibility = shouldShow
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }
        }

        private void CompartimentageArretsEquipementsCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            // Show/hide sub-panel for "Constat des arrêts d'équipements techniques associés"
            if (CompartimentageArretsSubPanel != null)
            {
                bool shouldShow = FunctionCompartimentageCheckBox.IsChecked == true &&
                                 CompartimentageArretsEquipementsCheckBox.IsChecked == true;
                CompartimentageArretsSubPanel.Visibility = shouldShow
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }
        }
        private void ReplaceFunctionDesenfumageContent(WordprocessingDocument doc, bool isFunctionDesenfumageChecked)
        {
            if (!isFunctionDesenfumageChecked)
            {
                // Remove the entire section if checkbox is unchecked
                RemoveFunctionDesenfumageSection(doc);
                return;
            }

            // Create the formatted content for Function Désenfumage
            var body = doc.MainDocumentPart.Document.Body;

            // Find all paragraphs containing the placeholder
            var paragraphs = body.Descendants<Word.Paragraph>()
                                 .Where(p => p.InnerText.Contains("FunctionDesenfumage"))
                                 .ToList();

            foreach (var paragraph in paragraphs)
            {
                // Clear the paragraph content
                paragraph.RemoveAllChildren<Word.Run>();

                // Add the formatted content
                AddFormattedFunctionDesenfumageContent(paragraph, doc.MainDocumentPart);
            }
        }

        private void RemoveFunctionDesenfumageSection(WordprocessingDocument doc)
        {
            var body = doc.MainDocumentPart.Document.Body;

            // Find paragraphs containing the placeholder
            var functionDesenfumageParagraphs = body.Descendants<Word.Paragraph>()
                                                    .Where(p => p.InnerText.Contains("FunctionDesenfumage"))
                                                    .ToList();

            foreach (var paragraph in functionDesenfumageParagraphs)
            {
                // Remove the entire paragraph containing the placeholder
                paragraph.Remove();
            }
        }

        private void AddFormattedFunctionDesenfumageContent(Word.Paragraph paragraph, MainDocumentPart mainPart)
        {
            // Ensure numbering definitions exist
            AddBulletNumbering(mainPart);

            // Heading: "1.3 Fonction Désenfumage" (Heading2 style, Arial 10pt Bold)
            var headingPara = new Word.Paragraph(
                new Word.ParagraphProperties(
                    new Word.ParagraphStyleId() { Val = "Heading2" }
                )
            );

            var runProps = new Word.RunProperties(
                new Word.RunFonts() { Ascii = "Arial" },
                new Word.FontSize() { Val = "20" }, // 10pt
                new Word.Bold()
            );

            var run = new Word.Run(runProps, new Word.Text("Fonction Désenfumage"));
            run.Append(new Word.CarriageReturn()); // add line break
            headingPara.Append(run);

            // Insert heading before placeholder
            paragraph.InsertBeforeSelf(headingPara);

            // Remove placeholder
            paragraph.Remove();

            // Main bullet points - only add if their corresponding checkbox is checked
            Word.Paragraph lastPara = headingPara;

            // Bullet 1: Essais de la commande manuelle
            if (DesenfumageCommandeManuelleCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Essais de la commande manuelle, par zone de désenfumage ZF ;", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 2: Constat des signalisations de position sécurité des DAS
            if (DesenfumageSignalisationSecuriteCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Constat des signalisations de position sécurité des DAS ;", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 3: Constat des arrêts d'équipements techniques associés
            if (DesenfumageArretsEquipementsCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Constat des arrêts d'équipements techniques associés :", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;

                // Sub-bullets for 3rd point - only add if parent checkbox is checked
                if (DesenfumageArretsVentilationCheckBox?.IsChecked == true)
                {
                    var subBullet = CreateSubBulletParagraph(mainPart, "Coupure ventilation de confort ;");
                    lastPara.InsertAfterSelf(subBullet);
                    lastPara = subBullet;
                }

                if (DesenfumageArretsAutresCheckBox?.IsChecked == true)
                {
                    var subBullet = CreateSubBulletParagraph(mainPart, "Autres (à préciser) ;");
                    lastPara.InsertAfterSelf(subBullet);
                    lastPara = subBullet;
                }
            }

            // Bullet 4: Essais de réarmement des DAS
            if (DesenfumageRearmementDASCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Essais de réarmement des DAS (mécanisme ou commande à distance) ;", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 5: Essais des commandes d'arrêt ventilateur
            if (DesenfumageArretVentilateurCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Essais des commandes d'arrêt ventilateur (arrêts pompiers) ;", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 6: Constat des signalisations de position d'attente et de sécurité
            if (DesenfumageSignalisationAttenteCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Constat des signalisations de position d'attente et de sécurité des DAS ;", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 7: Vérification des inter verrouillage
            if (DesenfumageInterVerrouillageCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Vérification des inter verrouillage (inhibition) entre ZF, si présence de conduits collectifs ;", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 8: Vérifications des retransmissions
            if (DesenfumageRetransmissionsCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Vérifications des retransmissions d'informations sur les tableaux répétiteurs du SMSI.", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }
        }
        private void FunctionDesenfumageCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            // Show/hide sub-panels based on main checkbox state
            if (FunctionDesenfumageSubPanel != null)
            {
                FunctionDesenfumageSubPanel.Visibility = FunctionDesenfumageCheckBox.IsChecked == true
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }

            if (DesenfumageArretsSubPanel != null)
            {
                // Only show arrets sub-panel if both main and parent checkbox are checked
                bool shouldShow = FunctionDesenfumageCheckBox.IsChecked == true &&
                                 DesenfumageArretsEquipementsCheckBox?.IsChecked == true;
                DesenfumageArretsSubPanel.Visibility = shouldShow
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }
        }

        private void DesenfumageArretsEquipementsCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            // Show/hide sub-panel for "Constat des arrêts d'équipements techniques associés"
            if (DesenfumageArretsSubPanel != null)
            {
                bool shouldShow = FunctionDesenfumageCheckBox.IsChecked == true &&
                                 DesenfumageArretsEquipementsCheckBox.IsChecked == true;
                DesenfumageArretsSubPanel.Visibility = shouldShow
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }
        }
        private void ReplaceFunctionDetectionContent(WordprocessingDocument doc, bool isFunctionDetectionChecked)
        {
            if (!isFunctionDetectionChecked)
            {
                // Remove the entire section if checkbox is unchecked
                RemoveFunctionDetectionSection(doc);
                return;
            }

            // Create the formatted content for Function Détection
            var body = doc.MainDocumentPart.Document.Body;

            // Find all paragraphs containing the placeholder
            var paragraphs = body.Descendants<Word.Paragraph>()
                                 .Where(p => p.InnerText.Contains("FunctionDetection"))
                                 .ToList();

            foreach (var paragraph in paragraphs)
            {
                // Clear the paragraph content
                paragraph.RemoveAllChildren<Word.Run>();

                // Add the formatted content
                AddFormattedFunctionDetectionContent(paragraph, doc.MainDocumentPart);
            }
        }

        private void RemoveFunctionDetectionSection(WordprocessingDocument doc)
        {
            var body = doc.MainDocumentPart.Document.Body;

            // Find paragraphs containing the placeholder
            var functionDetectionParagraphs = body.Descendants<Word.Paragraph>()
                                                  .Where(p => p.InnerText.Contains("FunctionDetection"))
                                                  .ToList();

            foreach (var paragraph in functionDetectionParagraphs)
            {
                // Remove the entire paragraph containing the placeholder
                paragraph.Remove();
            }
        }

        private void AddFormattedFunctionDetectionContent(Word.Paragraph paragraph, MainDocumentPart mainPart)
        {
            // Ensure numbering definitions exist
            AddBulletNumbering(mainPart);

            // Heading: "1.4 Fonction Détection" (Heading2 style, font size 10pt)
            var headingPara = new Word.Paragraph(
                new Word.ParagraphProperties(
                    new Word.ParagraphStyleId() { Val = "Heading2" }
                )
            );

            var runProps = new Word.RunProperties(
                new Word.RunFonts() { Ascii = "Arial" },
                new Word.FontSize() { Val = "20" }, // 10pt
                new Word.Bold()
            );

            var run = new Word.Run(runProps, new Word.Text("Fonction Détection"));
            run.Append(new Word.CarriageReturn()); // line break
            headingPara.Append(run);

            paragraph.InsertBeforeSelf(headingPara);
            paragraph.Remove(); // remove placeholder

            // Main bullet points - only add if their corresponding checkbox is checked
            Word.Paragraph lastPara = headingPara;

            // Bullet 1: Essais en alarme feu
            if (DetectionAlarmeFeuCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Essais en alarme feu, par zone de détection (échantillonnage :1 point par ZD minimum) ;", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 2: Vérification de l'adéquation des textes
            if (DetectionAdequationTextesCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Vérification de l'adéquation des textes de localisation paramétrées avec la localisation et l'affectation aux zones des points de détection, à partir des listings de programmation remis par l'installateur ;", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 3: Essais par sondage de dérangement
            if (DetectionSondageDerangementCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Essais par sondage de dérangement des circuits de détection (réalisé sur le point ZDA XX – adresse YYYY – circuit n° ZZ) ;", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 4: Constat de la signalisation de défaut
            if (DetectionSignalisationDefautCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Constat de la signalisation lumineuse de défaut correspondante sur l'US, vérification du nombre et de la perte de points de détection ;", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }

            // Bullet 5: En présence de tableau(x) répétiteur(s)
            if (DetectionTableauxRepetiteursCheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "En présence de tableau(x) répétiteur(s) d'exploitation sur l'installation :", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;

                // Sub-bullets for 5th point - only add if parent checkbox is checked
                if (DetectionSignalisationAlarmeCheckBox?.IsChecked == true)
                {
                    var subPara = CreateSubBulletParagraph(mainPart, "Vérification de la signalisation d'alarme feu et de dérangement ;");
                    lastPara.InsertAfterSelf(subPara);
                    lastPara = subPara;
                }

                if (DetectionDefautLiaisonECSCheckBox?.IsChecked == true)
                {
                    var subPara = CreateSubBulletParagraph(mainPart, "Vérification du défaut de liaison de l'ECS au TRE ;");
                    lastPara.InsertAfterSelf(subPara);
                    lastPara = subPara;
                }

                if (DetectionDefautAlimentationTRECheckBox?.IsChecked == true)
                {
                    var subPara = CreateSubBulletParagraph(mainPart, "Vérification du défaut d'alimentation du TRE.");
                    lastPara.InsertAfterSelf(subPara);
                    lastPara = subPara;
                }
            }

            // Bullet 6: Essais d'efficacité de la DAI
            if (DetectionEfficaciteDAICheckBox?.IsChecked == true)
            {
                var bulletPara = CreateBulletParagraph(mainPart,
                    "Essais d'efficacité de la Détection Automatique d'Incendie, par foyer-type de site selon l'annexe A de la norme NF S61-970 (en cas de non-respect de l'obligation de moyen) :", 0);
                lastPara.InsertAfterSelf(bulletPara);
                lastPara = bulletPara;
            }
        }
        private void FunctionDetectionCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            // Show/hide sub-panels based on main checkbox state
            if (FunctionDetectionSubPanel != null)
            {
                FunctionDetectionSubPanel.Visibility = FunctionDetectionCheckBox.IsChecked == true
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }

            if (DetectionTableauxRepetiteursSubPanel != null)
            {
                // Only show tableaux répétiteurs sub-panel if both main and parent checkbox are checked
                bool shouldShow = FunctionDetectionCheckBox.IsChecked == true &&
                                 DetectionTableauxRepetiteursCheckBox?.IsChecked == true;
                DetectionTableauxRepetiteursSubPanel.Visibility = shouldShow
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }
        }

        private void DetectionTableauxRepetiteursCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            // Show/hide sub-panel for "En présence de tableau(x) répétiteur(s)"
            if (DetectionTableauxRepetiteursSubPanel != null)
            {
                bool shouldShow = FunctionDetectionCheckBox.IsChecked == true &&
                                 DetectionTableauxRepetiteursCheckBox.IsChecked == true;
                DetectionTableauxRepetiteursSubPanel.Visibility = shouldShow
                    ? Visibility.Visible
                    : Visibility.Collapsed;
            }
        }
        private Word.Paragraph CreateSubBulletParagraph(MainDocumentPart mainPart, string text)
        {
            // Paragraph properties with indentation
            var pPr = new Word.ParagraphProperties(
                new Word.Indentation() { Left = "1440", Hanging = "360" }
            );

            // Hardcode the bullet as "– " in the run itself
            var p = new Word.Paragraph(pPr);

            // Add dash as bullet
            var bulletRun = new Word.Run(
                new Word.RunProperties(
                    new Word.RunFonts() { Ascii = "Arial" },
                    new Word.FontSize() { Val = "20" }
                ),
                new Word.Text("– ") { Space = SpaceProcessingModeValues.Preserve }
            );

            // Add text content
            var textRun = new Word.Run(
                new Word.RunProperties(
                    new Word.RunFonts() { Ascii = "Arial" },
                    new Word.FontSize() { Val = "20" }
                ),
                new Word.Text(text)
            );

            p.Append(bulletRun);
            p.Append(textRun);

            return p;
        }


        // Create a bullet paragraph
        private Word.Paragraph CreateBulletParagraph(MainDocumentPart mainPart, string text, int level)
        {
            var pPr = new Word.ParagraphProperties(
                new Word.NumberingProperties(
                    new Word.NumberingLevelReference() { Val = level },
                    new Word.NumberingId() { Val = 1 }
                )
            );

            // Force indentation per level
            if (level == 0) // main bullet (➢)
                pPr.Append(new Word.Indentation() { Left = "720", Hanging = "360" });
            else if (level == 1) // sub bullet (–)
                pPr.Append(new Word.Indentation() { Left = "1440", Hanging = "360" });

            var p = new Word.Paragraph(pPr);
            AddFormattedRun(p, text, false, false, "20"); // Arial, 10pt
            return p;
        }


        // Define bullets: level 0 = ➢, level 1 = dash
        private void AddBulletNumbering(MainDocumentPart mainPart)
        {
            var numberingPart = mainPart.NumberingDefinitionsPart;
            if (numberingPart == null)
            {
                numberingPart = mainPart.AddNewPart<NumberingDefinitionsPart>();
                numberingPart.Numbering = new Word.Numbering();
            }

            if (!numberingPart.Numbering.Elements<Word.AbstractNum>().Any(n => n.AbstractNumberId.Value == 1))
            {
                var abstractNum = new Word.AbstractNum(
                    // Level 0 bullets (➢)
                    new Word.Level(
                        new Word.NumberingFormat() { Val = Word.NumberFormatValues.Bullet },
                        new Word.LevelText() { Val = "➢" },
                        new Word.LevelJustification() { Val = Word.LevelJustificationValues.Left }
                    )
                    { LevelIndex = 0 },

                    // Level 1 bullets (– dash)
                    new Word.Level(
                        new Word.NumberingFormat() { Val = Word.NumberFormatValues.Bullet },
                        new Word.LevelText() { Val = "–" }, // 🔥 force dash for sub-bullets
                        new Word.LevelJustification() { Val = Word.LevelJustificationValues.Left }
                    )
                    { LevelIndex = 1 }
                )
                { AbstractNumberId = 1 };

                numberingPart.Numbering.Append(abstractNum);
                numberingPart.Numbering.Append(new Word.NumberingInstance(
                    new Word.AbstractNumId() { Val = 1 }
                )
                { NumberID = 1 });
            }
        }



        private void AddFormattedRun(Word.Paragraph paragraph, string text, bool isBold, bool isItalic, string fontSize)
        {
            Word.Run run = new Word.Run();

            Word.RunProperties runProperties = new Word.RunProperties();
            runProperties.Append(new Word.RunFonts() { Ascii = "Arial" });
            runProperties.Append(new Word.FontSize() { Val = fontSize });

            if (isBold)
            {
                runProperties.Append(new Word.Bold());
            }

            if (isItalic)
            {
                runProperties.Append(new Word.Italic());
            }

            run.AppendChild(runProperties);
            run.AppendChild(new Word.Text(text)
            {
                Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve
            });

            paragraph.AppendChild(run);
        }


        private void AddLineBreak(Word.Paragraph paragraph)
        {
            paragraph.AppendChild(new Word.Run(new Word.Break()));
        }
        private void ReplaceParticipantsTable(WordprocessingDocument doc)
        {
            try
            {
                var participants = LoadParticipants();
                var body = doc.MainDocumentPart.Document.Body;

                // Alternative 1: Find table that comes immediately after "Participants :" text
                var participantsText = body.Descendants<Word.Run>()
                                         .FirstOrDefault(r => r.InnerText.Contains("Participants"));

                if (participantsText == null)
                {
                    System.Diagnostics.Debug.WriteLine("Participants text not found");
                    return;
                }

                // Find the next table after the "Participants" text
                var currentElement = participantsText.Parent;
                Word.Table targetTable = null;

                while (currentElement != null)
                {
                    currentElement = currentElement.NextSibling();
                    if (currentElement is Word.Table table)
                    {
                        targetTable = table;
                        break;
                    }
                    // Also check if the next sibling contains a table
                    var nestedTable = currentElement?.Descendants<Word.Table>().FirstOrDefault();
                    if (nestedTable != null)
                    {
                        targetTable = nestedTable;
                        break;
                    }
                }

                if (targetTable == null)
                {
                    System.Diagnostics.Debug.WriteLine("Could not find table after Participants text");
                    return;
                }

                // Clear all rows from the target table
                targetTable.RemoveAllChildren<Word.TableRow>();

                // Add table properties if they don't exist
                if (targetTable.Elements<Word.TableProperties>().FirstOrDefault() == null)
                {
                    Word.TableProperties tableProps = new Word.TableProperties(
                        new Word.TableBorders(
                            new Word.TopBorder() { Val = Word.BorderValues.Single, Size = 4 },
                            new Word.BottomBorder() { Val = Word.BorderValues.Single, Size = 4 },
                            new Word.LeftBorder() { Val = Word.BorderValues.Single, Size = 4 },
                            new Word.RightBorder() { Val = Word.BorderValues.Single, Size = 4 },
                            new Word.InsideHorizontalBorder() { Val = Word.BorderValues.Single, Size = 4 },
                            new Word.InsideVerticalBorder() { Val = Word.BorderValues.Single, Size = 4 }
                        )
                    );
                    targetTable.PrependChild(tableProps);
                }

                // Add header row
                Word.TableRow headerRow = CreateHeaderRow();
                targetTable.AppendChild(headerRow);

                // Add participant rows
                foreach (var participant in participants)
                {
                    Word.TableRow participantRow = CreateParticipantRow(participant);
                    targetTable.AppendChild(participantRow);
                }

                System.Diagnostics.Debug.WriteLine($"Successfully replaced table after Participants with {participants.Count} participants");
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error replacing participants table: {ex.Message}");
            }
        }

        private Word.TableRow CreateHeaderRow()
        {
            Word.TableRow row = new Word.TableRow();

            Word.TableCell nomCell = CreateTableCell("Nom", true, 2500);
            Word.TableCell organismeCell = CreateTableCell("Organisme", true, 3000);
            Word.TableCell fonctionCell = CreateTableCell("Fonction", true, 4000);

            row.Append(nomCell);
            row.Append(organismeCell);
            row.Append(fonctionCell);

            return row;
        }

        private Word.TableRow CreateParticipantRow(Participant participant)
        {
            Word.TableRow row = new Word.TableRow();

            Word.TableCell nomCell = CreateTableCell(participant.Nom, false, 2500);
            Word.TableCell organismeCell = CreateTableCell(participant.Organisme ?? "", false, 3000);
            Word.TableCell fonctionCell = CreateTableCell(participant.Fonction ?? "", false, 4000);

            row.Append(nomCell);
            row.Append(organismeCell);
            row.Append(fonctionCell);

            return row;
        }

        private Word.TableCell CreateTableCell(string text, bool isHeader, int width)
        {
            Word.TableCell cell = new Word.TableCell();

            Word.TableCellProperties cellProperties = new Word.TableCellProperties(
                new Word.TableCellWidth() { Type = Word.TableWidthUnitValues.Dxa, Width = width.ToString() },
                new Word.TableCellBorders(
                    new Word.TopBorder() { Val = Word.BorderValues.Single, Size = 4 },
                    new Word.BottomBorder() { Val = Word.BorderValues.Single, Size = 4 },
                    new Word.LeftBorder() { Val = Word.BorderValues.Single, Size = 4 },
                    new Word.RightBorder() { Val = Word.BorderValues.Single, Size = 4 }
                ),
                new Word.TableCellVerticalAlignment() { Val = Word.TableVerticalAlignmentValues.Center }
            );
            cell.AppendChild(cellProperties);

            Word.Paragraph paragraph = new Word.Paragraph();
            Word.ParagraphProperties paragraphProperties = new Word.ParagraphProperties(
                new Word.SpacingBetweenLines() { After = "0", Line = "240", LineRule = Word.LineSpacingRuleValues.Auto },
                new Word.Justification() { Val = Word.JustificationValues.Left }
            );
            paragraph.AppendChild(paragraphProperties);

            Word.Run run = new Word.Run();
            Word.RunProperties runProperties = new Word.RunProperties();

            if (isHeader)
            {
                runProperties.Append(new Word.Bold());
            }

            runProperties.Append(new Word.FontSize() { Val = "20" });
            runProperties.Append(new Word.RunFonts() { Ascii = "Arial" });

            run.AppendChild(runProperties);
            run.AppendChild(new Word.Text(text));

            paragraph.AppendChild(run);
            cell.AppendChild(paragraph);

            return cell;
        }
        private void ReplaceCheckBox2(WordprocessingDocument doc, string placeholder, bool isChecked, string label)
        {
            string symbol = isChecked ? "☑" : "☐";

            var body = doc.MainDocumentPart.Document.Body;

            // Find all paragraphs containing the placeholder
            var paragraphs = body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>()
                                 .Where(p => p.InnerText.Contains(placeholder));

            foreach (var p in paragraphs)
            {
                // Remove runs containing placeholder
                foreach (var run in p.Descendants<DocumentFormat.OpenXml.Wordprocessing.Run>()
                                     .Where(r => r.InnerText.Contains(placeholder))
                                     .ToList())
                {
                    run.Remove();
                }

                // Insert checkbox symbol
                // Insert checkbox symbol
                var checkRun = new DocumentFormat.OpenXml.Wordprocessing.Run(
                    new DocumentFormat.OpenXml.Wordprocessing.Text(symbol)
                    {
                        Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve
                    }
                );

                // Conditional font size
                string fontSize = isChecked ? "22" : "36";

                var checkProps = new DocumentFormat.OpenXml.Wordprocessing.RunProperties(
                    new DocumentFormat.OpenXml.Wordprocessing.RunFonts() { Ascii = "Segoe UI Symbol" },
                    new DocumentFormat.OpenXml.Wordprocessing.FontSize() { Val = fontSize }
                );
                checkRun.PrependChild(checkProps);

                // Insert label text
                // Insert label text with proper spacing
                var labelRun = new DocumentFormat.OpenXml.Wordprocessing.Run(
                    new DocumentFormat.OpenXml.Wordprocessing.Text(" " + label + "     ")
                    {
                        Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve
                    }
                );
                var labelProps = new DocumentFormat.OpenXml.Wordprocessing.RunProperties(
                    new DocumentFormat.OpenXml.Wordprocessing.RunFonts() { Ascii = "Arial" },
                    new DocumentFormat.OpenXml.Wordprocessing.FontSize() { Val = "20" } // 10 pt
                );
                labelRun.PrependChild(labelProps);

                // Add new runs into paragraph
                p.Append(checkRun);
                p.Append(labelRun);
            }
        }
        private void ReplaceCheckBox(WordprocessingDocument doc, string placeholder, bool isChecked, string label)
        {
            string symbol = isChecked ? "☑" : "☐";

            var body = doc.MainDocumentPart.Document.Body;

            // Find all paragraphs containing the placeholder
            var paragraphs = body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>()
                                 .Where(p => p.InnerText.Contains(placeholder));

            foreach (var p in paragraphs)
            {
                // Remove runs containing placeholder
                foreach (var run in p.Descendants<DocumentFormat.OpenXml.Wordprocessing.Run>()
                                     .Where(r => r.InnerText.Contains(placeholder))
                                     .ToList())
                {
                    run.Remove();
                }

                // Insert checkbox symbol
                // Insert checkbox symbol
                var checkRun = new DocumentFormat.OpenXml.Wordprocessing.Run(
                    new DocumentFormat.OpenXml.Wordprocessing.Text(symbol)
                    {
                        Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve
                    }
                );

                // Conditional font size
                string fontSize = isChecked ? "22" : "36";

                var checkProps = new DocumentFormat.OpenXml.Wordprocessing.RunProperties(
                    new DocumentFormat.OpenXml.Wordprocessing.RunFonts() { Ascii = "Segoe UI Symbol" },
                    new DocumentFormat.OpenXml.Wordprocessing.FontSize() { Val = fontSize }
                );
                checkRun.PrependChild(checkProps);

                // Insert label text
                // Insert label text with proper spacing
                var labelRun = new DocumentFormat.OpenXml.Wordprocessing.Run(
                    new DocumentFormat.OpenXml.Wordprocessing.Text(" " + label + " ")
                    {
                        Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve
                    }
                );
                var labelProps = new DocumentFormat.OpenXml.Wordprocessing.RunProperties(
                    new DocumentFormat.OpenXml.Wordprocessing.RunFonts() { Ascii = "Arial" },
                    new DocumentFormat.OpenXml.Wordprocessing.FontSize() { Val = "20" } // 10 pt
                );
                labelRun.PrependChild(labelProps);

                // Add new runs into paragraph
                p.Append(checkRun);
                p.Append(labelRun);
            }
        }
        private string GetNextSequentialFileName(string folderPath, string baseFileName)
        {
            string extension = ".docx";
            string searchPattern = baseFileName + "*" + extension;

            var existingFiles = Directory.GetFiles(folderPath, searchPattern);

            if (existingFiles.Length == 0)
            {
                // No files exist yet, use the base name
                return baseFileName + extension;
            }

            // Find the highest number used so far
            int maxNumber = 0;
            foreach (string file in existingFiles)
            {
                string fileName = System.IO.Path.GetFileNameWithoutExtension(file);

                if (fileName == baseFileName)
                {
                    maxNumber = Math.Max(maxNumber, 1);
                }
                else if (fileName.StartsWith(baseFileName + " ("))
                {
                    // Extract number from "filename (X)" pattern
                    string numberPart = fileName.Substring(baseFileName.Length + 2);
                    numberPart = numberPart.TrimEnd(')');

                    if (int.TryParse(numberPart, out int fileNumber))
                    {
                        maxNumber = Math.Max(maxNumber, fileNumber);
                    }
                }
            }

            if (maxNumber == 0)
            {
                // This should not happen, but as fallback
                return baseFileName + extension;
            }
            else if (maxNumber == 1 && !existingFiles.Any(f =>
                     System.IO.Path.GetFileNameWithoutExtension(f) == baseFileName))
            {
                // Special case: if we have "(1)" but no base file, use base name
                return baseFileName + extension;
            }
            else
            {
                // Use the next number
                return $"{baseFileName} ({maxNumber + 1}){extension}";
            }
        }
        private string GetContentFromElement(UIElement element)
        {
            switch (element)
            {
                case TextBox textBox:
                    return textBox.Text;
                case StackPanel stackPanel:
                    var textValues = new List<string>();
                    foreach (var child in stackPanel.Children)
                    {
                        if (child is TextBox tb)
                            textValues.Add(tb.Text);
                        else if (child is System.Windows.Controls.CheckBox cb)
                            textValues.Add(cb.IsChecked == true ? "Checked" : "Unchecked");
                        else if (child is TextBlock textBlock)
                            textValues.Add(textBlock.Text);
                    }
                    return string.Join(" | ", textValues);
                case System.Windows.Controls.CheckBox checkBox:
                    return checkBox.IsChecked == true ? "Checked" : "Unchecked";
                default:
                    return string.Empty;
            }
        }
        private void ReplaceCorrelationTableWithGridData(WordprocessingDocument doc)
        {
            try
            {
                var body = doc.MainDocumentPart.Document.Body;

                // Debug: Log all tables first to understand the document structure
                DebugAllTables(doc);

                // Method 1: Look for the exact section heading with improved search
                var correlationHeading = body.Descendants<Word.Paragraph>()
                    .FirstOrDefault(p => p.InnerText.Contains("Vérifications des corrélation ZD/ZS (scénarios)") ||
                                       p.InnerText.Contains("Vérifications des corrélation") ||
                                       p.InnerText.Contains("corrélation ZD/ZS"));

                if (correlationHeading != null)
                {
                    Debug.WriteLine($"Found correlation heading: '{correlationHeading.InnerText.Trim()}'");
                    ReplaceTableAfterElement(correlationHeading, body);
                    return;
                }

                // Method 2: Look for the legend text with variations
                var legendParagraph = body.Descendants<Word.Paragraph>()
                    .FirstOrDefault(p => p.InnerText.Contains("Légende :") &&
                                       (p.InnerText.Contains("Concluant") || p.InnerText.Contains("Non Concluant")));

                if (legendParagraph != null)
                {
                    Debug.WriteLine($"Found legend paragraph: '{legendParagraph.InnerText.Trim()}'");
                    ReplaceTableAfterElement(legendParagraph, body);
                    return;
                }

                // Method 3: Look for table with specific pattern
                var allTables = body.Descendants<Word.Table>().ToList();
                Debug.WriteLine($"Found {allTables.Count} total tables in document");

                // Try to find table by position (often after specific headings)
                foreach (var table in allTables)
                {
                    if (IsLikelyCorrelationTable(table))
                    {
                        Debug.WriteLine("Found likely correlation table by characteristics");
                        ReplaceTableContent(table);
                        return;
                    }
                }

                // Method 4: If no specific table found, use the first suitable table
                if (allTables.Count > 0)
                {
                    Debug.WriteLine($"Using first table as fallback (table 1 of {allTables.Count})");
                    ReplaceTableContent(allTables[0]);
                    return;
                }

                Debug.WriteLine("No correlation table found or replaced");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing correlation table: {ex.Message}");
            }
        }

        private void ReplaceTableAfterElement(OpenXmlElement element, Body body)
        {
            if (element == null) return;

            var currentElement = element;
            int searchLimit = 20; // Prevent infinite loops
            int searches = 0;

            // Search through siblings to find the table
            while (currentElement != null && searches < searchLimit)
            {
                searches++;
                currentElement = currentElement.NextSibling();

                if (currentElement == null) break;

                // Check if current element is a table
                if (currentElement is Word.Table table)
                {
                    Debug.WriteLine($"Found table after {searches} searches");
                    ReplaceTableContent(table);
                    return;
                }

                // Check for tables within the current element (like in paragraphs with tables)
                var nestedTables = currentElement.Descendants<Word.Table>().ToList();
                if (nestedTables.Any())
                {
                    Debug.WriteLine($"Found {nestedTables.Count} nested tables after {searches} searches");
                    ReplaceTableContent(nestedTables.First());
                    return;
                }

                // Safety break - if we hit a major new section
                if (currentElement is Word.Paragraph para)
                {
                    string text = para.InnerText.Trim();
                    if (!string.IsNullOrEmpty(text) &&
                        (text.StartsWith("#") || text.StartsWith("3.") || text.Length > 200))
                    {
                        Debug.WriteLine($"Stopping search at new section: '{text.Substring(0, Math.Min(50, text.Length))}...'");
                        break;
                    }
                }
            }

            Debug.WriteLine($"Table not found after {searches} searches from element");
        }

        private bool IsLikelyCorrelationTable(Word.Table table)
        {
            try
            {
                var rows = table.Elements<Word.TableRow>().ToList();
                if (rows.Count < 2) return false; // Need at least header and data rows

                var firstRowCells = rows.First().Elements<Word.TableCell>().ToList();

                // Check for typical correlation table characteristics
                bool hasEmptyCells = false;
                bool hasTypicalStructure = false;

                // Count empty or nearly empty cells
                int emptyCount = 0;
                int totalCells = 0;

                foreach (var row in rows)
                {
                    var cells = row.Elements<Word.TableCell>();
                    totalCells += cells.Count();

                    foreach (var cell in cells)
                    {
                        string cellText = cell.InnerText.Trim();
                        if (string.IsNullOrEmpty(cellText) || cellText == " " || cellText.Length <= 2)
                        {
                            emptyCount++;
                        }
                    }
                }

                // If most cells are empty, it's likely our target table
                if (totalCells > 0 && (float)emptyCount / totalCells > 0.6f)
                {
                    Debug.WriteLine($"Table has {emptyCount}/{totalCells} empty cells - likely correlation table");
                    hasEmptyCells = true;
                }

                // Check for typical column count (6 columns as in your example)
                if (firstRowCells.Count >= 4 && firstRowCells.Count <= 8)
                {
                    Debug.WriteLine($"Table has {firstRowCells.Count} columns - typical for correlation table");
                    hasTypicalStructure = true;
                }

                return hasEmptyCells || hasTypicalStructure;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error checking table characteristics: {ex.Message}");
                return false;
            }
        }

        private void DebugAllTables(WordprocessingDocument doc)
        {
            try
            {
                var body = doc.MainDocumentPart.Document.Body;
                var allTables = body.Descendants<Word.Table>().ToList();

                Debug.WriteLine($"=== DEBUG: Found {allTables.Count} tables in document ===");

                for (int i = 0; i < allTables.Count; i++)
                {
                    var table = allTables[i];
                    var rows = table.Elements<Word.TableRow>().ToList();

                    Debug.WriteLine($"Table {i + 1}:");
                    Debug.WriteLine($"  - Rows: {rows.Count}");

                    if (rows.Any())
                    {
                        var firstRowCells = rows.First().Elements<Word.TableCell>().ToList();
                        Debug.WriteLine($"  - Columns: {firstRowCells.Count}");

                        // Sample some content
                        string sampleText = rows.First().InnerText.Trim();
                        if (sampleText.Length > 50) sampleText = sampleText.Substring(0, 50) + "...";
                        Debug.WriteLine($"  - Sample text: '{sampleText}'");
                    }

                    // Check what comes before this table
                    var previousSibling = table.PreviousSibling();
                    if (previousSibling is Word.Paragraph prevPara)
                    {
                        string prevText = prevPara.InnerText.Trim();
                        if (prevText.Length > 50) prevText = prevText.Substring(0, 50) + "...";
                        Debug.WriteLine($"  - Previous element: '{prevText}'");
                    }

                    Debug.WriteLine($"  - Is correlation table: {IsLikelyCorrelationTable(table)}");
                    Debug.WriteLine("");
                }
                Debug.WriteLine("=== END DEBUG ===");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error in DebugAllTables: {ex.Message}");
            }
        }

        private Dictionary<int, List<string>> GetTransposedGridData()
        {
            var transposedData = new Dictionary<int, List<string>>();

            if (RemarksGrid == null)
            {
                Debug.WriteLine("RemarksGrid is null - no data available");
                return transposedData;
            }

            try
            {
                int totalColumns = RemarksGrid.ColumnDefinitions.Count;
                int totalRows = RemarksGrid.RowDefinitions.Count;

                Debug.WriteLine($"Transposing grid data: {totalRows} rows × {totalColumns} columns");

                // Get ZDA and ZDM counts from CCF details
                int zdaCount = GetZDACountFromCCF();
                int zdmCount = GetZDMCountFromCCF();
                int totalDynamicColumns = zdaCount + zdmCount;

                Debug.WriteLine($"Total dynamic columns based on CCF: {totalDynamicColumns}");

                // Process ALL rows including Type N°Zone (row index 1)
                for (int gridRow = 0; gridRow < totalRows; gridRow++)
                {
                    // Skip ONLY the Commentaire row (row index 1) - KEEP N° and Type N°Zone
                    if (gridRow == 1) // Commentaire row
                    {
                        Debug.WriteLine($"Skipping row {gridRow} (Commentaire)");
                        continue;
                    }

                    var columnData = new List<string>();

                    // Include ALL columns (both checked and unchecked)
                    for (int gridCol = 1; gridCol <= totalDynamicColumns; gridCol++) // Include all dynamic columns
                    {
                        // Make sure we don't exceed the actual grid columns
                        if (gridCol >= totalColumns)
                        {
                            Debug.WriteLine($"Warning: gridCol {gridCol} exceeds totalColumns {totalColumns}");
                            columnData.Add(""); // Add empty cell for missing columns
                            continue;
                        }

                        var element = GetChildAtPosition(gridRow, gridCol);
                        string content = GetContentFromElement(element);

                        // Convert checkbox text to symbols for Results column
                        if (gridRow == 7) // Results row (8th row, index 7)
                        {
                            content = ConvertCheckboxTextToSymbols(content);
                        }

                        columnData.Add(content ?? "");
                    }

                    // Always add the row, even if some cells are empty
                    if (columnData.Count > 0)
                    {
                        // Adjust the key - we're only skipping Commentaire row (index 1)
                        // So for rows after Commentaire, subtract 1
                        int adjustedKey = gridRow > 1 ? gridRow - 1 : gridRow;
                        transposedData[adjustedKey] = columnData;
                        Debug.WriteLine($"Row {gridRow} -> Key {adjustedKey}: {columnData.Count} cells, header: '{GetGridRowHeader(adjustedKey)}'");
                    }
                }

                Debug.WriteLine($"Transposed data: {transposedData.Count} columns with data from {totalDynamicColumns} total columns");

                // Debug: Show what columns we have
                foreach (var kvp in transposedData)
                {
                    Debug.WriteLine($"Column {kvp.Key} ('{GetGridRowHeader(kvp.Key)}'): {kvp.Value.Count} cells");
                    for (int i = 0; i < kvp.Value.Count; i++)
                    {
                        Debug.WriteLine($"  Cell {i}: '{kvp.Value[i]}'");
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error in GetTransposedGridData: {ex.Message}");
            }

            return transposedData;
        }

        // Remove or modify the GetIncludedColumnsBasedOnResultsCheckbox method since we're not using it anymore
        private List<int> GetAllColumns(int zdaCount, int zdmCount)
        {
            var allColumns = new List<int>();
            int totalColumns = zdaCount + zdmCount;

            for (int gridCol = 1; gridCol <= totalColumns; gridCol++)
            {
                allColumns.Add(gridCol);
            }

            Debug.WriteLine($"Including all {allColumns.Count} columns (both checked and unchecked)");
            return allColumns;
        }

        private List<int> GetIncludedColumnsBasedOnResultsCheckbox(int zdaCount, int zdmCount)
        {
            var includedColumns = new List<int>();

            try
            {
                int totalColumns = zdaCount + zdmCount;
                int resultsRowIndex = 7; // Results row index

                for (int gridCol = 1; gridCol <= totalColumns; gridCol++)
                {
                    var element = GetChildAtPosition(resultsRowIndex, gridCol);
                    if (element != null)
                    {
                        string content = GetContentFromElement(element);

                        // Check if this column has the checkbox checked
                        bool isChecked = IsCheckboxChecked(content);

                        if (isChecked)
                        {
                            includedColumns.Add(gridCol);
                            Debug.WriteLine($"Column {gridCol} included (checkbox checked)");
                        }
                        else
                        {
                            Debug.WriteLine($"Column {gridCol} excluded (checkbox unchecked)");
                        }
                    }
                    else
                    {
                        Debug.WriteLine($"Column {gridCol} - element not found, excluding");
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error checking included columns: {ex.Message}");
            }

            return includedColumns;
        }

        private bool IsCheckboxChecked(string content)
        {
            if (string.IsNullOrEmpty(content))
                return false;

            // Check if the content indicates a checked checkbox
            // This depends on how your checkbox content is stored in the grid
            return content.Contains("Checked") ||
                   content.Contains("☑") ||
                   content.Trim().ToLower() == "true" ||
                   content.Trim() == "1";
        }

        private string ConvertCheckboxTextToSymbols(string content)
        {
            if (string.IsNullOrEmpty(content))
                return content;

            // Replace "Checked" with "☑" and "Unchecked" with "☐"
            return content.Replace("Checked", "☑")
                          .Replace("Unchecked", "☐");
        }

        private int GetZDMCountFromCCF()
        {
            try
            {
                if (File.Exists("CCF_details.txt"))
                {
                    string[] lines = File.ReadAllLines("CCF_details.txt");
                    foreach (string line in lines)
                    {
                        if (line.StartsWith("ZDM:"))
                        {
                            if (int.TryParse(line.Split(':')[1].Trim(), out int zdm))
                            {
                                return zdm;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error reading ZDM count: {ex.Message}");
            }

            return 0; // Default fallback
        }

        private int GetZDACountFromCCF()
        {
            try
            {
                if (File.Exists("CCF_details.txt"))
                {
                    string[] lines = File.ReadAllLines("CCF_details.txt");
                    foreach (string line in lines)
                    {
                        if (line.StartsWith("ZDA:"))
                        {
                            if (int.TryParse(line.Split(':')[1].Trim(), out int zda))
                            {
                                return zda;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error reading ZDA count: {ex.Message}");
            }

            return 0; // Default fallback
        }

        private void ReplaceTableContent(Word.Table existingTable)
        {
            try
            {
                Debug.WriteLine("Starting table content replacement...");

                // Get transposed grid data (now includes all columns)
                var gridData = GetTransposedGridData();

                if (!gridData.Any())
                {
                    Debug.WriteLine("No grid data available for table replacement");
                    return;
                }

                // Clear existing rows but keep table structure
                existingTable.RemoveAllChildren<Word.TableRow>();
                Debug.WriteLine("Cleared existing table rows");

                // Set table width to exactly 10773 DXA
                var tableWidth = "10773";

                // Ensure table properties exist with center alignment and fixed width
                if (!existingTable.Elements<Word.TableProperties>().Any())
                {
                    var tableProps = new Word.TableProperties(
                        new Word.TableBorders(
                            new Word.TopBorder() { Val = Word.BorderValues.Single, Size = 4 },
                            new Word.BottomBorder() { Val = Word.BorderValues.Single, Size = 4 },
                            new Word.LeftBorder() { Val = Word.BorderValues.Single, Size = 4 },
                            new Word.RightBorder() { Val = Word.BorderValues.Single, Size = 4 },
                            new Word.InsideHorizontalBorder() { Val = Word.BorderValues.Single, Size = 4 },
                            new Word.InsideVerticalBorder() { Val = Word.BorderValues.Single, Size = 4 }
                        ),
                        new Word.TableWidth() { Width = tableWidth, Type = Word.TableWidthUnitValues.Dxa },
                        new Word.TableJustification() { Val = Word.TableRowAlignmentValues.Center },
                        new Word.TableLayout() { Type = Word.TableLayoutValues.Fixed } // Fixed layout for precise column widths
                    );
                    existingTable.PrependChild(tableProps);
                    Debug.WriteLine("Added table properties with fixed width 10773 DXA");
                }
                else
                {
                    // Update existing table properties
                    var tableProps = existingTable.Elements<Word.TableProperties>().First();

                    // Update table width
                    var widthProp = tableProps.Elements<Word.TableWidth>().FirstOrDefault();
                    if (widthProp != null)
                    {
                        widthProp.Width = tableWidth;
                    }
                    else
                    {
                        tableProps.Append(new Word.TableWidth() { Width = tableWidth, Type = Word.TableWidthUnitValues.Dxa });
                    }

                    // Update layout to fixed
                    var layoutProp = tableProps.Elements<Word.TableLayout>().FirstOrDefault();
                    if (layoutProp != null)
                    {
                        layoutProp.Type = Word.TableLayoutValues.Fixed;
                    }
                    else
                    {
                        tableProps.Append(new Word.TableLayout() { Type = Word.TableLayoutValues.Fixed });
                    }

                    Debug.WriteLine("Updated existing table properties to fixed width 10773 DXA");
                }

                // Create the transposed table content with ALL data
                CreateTransposedTable(existingTable, gridData);

                Debug.WriteLine("Successfully replaced correlation table content with fixed 10773 DXA width");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error in ReplaceTableContent: {ex.Message}");
            }
        }

        private void CreateTransposedTable(Word.Table table, Dictionary<int, List<string>> transposedData)
        {
            if (!transposedData.Any())
            {
                Debug.WriteLine("No transposed data available for table creation");
                return;
            }

            try
            {
                // Determine the number of rows and columns from the transposed data
                int numTableRows = transposedData.Values.First().Count; // Number of dynamic columns
                int numTableColumns = transposedData.Count; // Number of grid rows (excluding commentaire)

                Debug.WriteLine($"Creating transposed table: {numTableColumns} columns × {numTableRows} rows");

                // Calculate column widths - distribute 10773 DXA across columns
                // We have (numTableColumns - 1) actual columns since we skip N° column
                int actualColumnCount = numTableColumns - 1;
                if (actualColumnCount <= 0) actualColumnCount = 1; // Ensure at least one column

                // Calculate width per column (total 10773 DXA)
                int columnWidth = 10773 / actualColumnCount;
                Debug.WriteLine($"Table width: 10773 DXA, {actualColumnCount} columns, {columnWidth} DXA per column");

                // Create header row - KEEP Type N°Zone, REMOVE only N° column
                var headerRow = new Word.TableRow();
                for (int col = 0; col < numTableColumns; col++)
                {
                    string headerText = GetGridRowHeader(col);

                    // Skip ONLY the N° column (index 0)
                    if (col == 0)
                    {
                        Debug.WriteLine("Skipping N° column in header");
                        continue;
                    }

                    var headerCell = CreateTableCell2(headerText, true, columnWidth, -1, col);
                    headerRow.Append(headerCell);
                }
                table.Append(headerRow);
                Debug.WriteLine("Added header row");

                // Create data rows - include ALL data
                for (int tableRow = 0; tableRow < numTableRows; tableRow++)
                {
                    var row = new Word.TableRow();

                    for (int tableCol = 0; tableCol < numTableColumns; tableCol++)
                    {
                        // Skip ONLY the N° column (index 0) - KEEP Type N°Zone (index 1)
                        if (tableCol == 0)
                        {
                            continue;
                        }

                        string cellContent = "";
                        if (transposedData.ContainsKey(tableCol) && tableRow < transposedData[tableCol].Count)
                        {
                            cellContent = transposedData[tableCol][tableRow] ?? "";

                            // For empty cells in non-results rows, you might want to add a placeholder
                            if (string.IsNullOrWhiteSpace(cellContent) && tableCol != 6) // Not results column
                            {
                                cellContent = " "; // Space to maintain table structure
                            }
                        }

                        var cell = CreateTableCell2(cellContent, false, columnWidth, tableRow, tableCol);
                        row.Append(cell);
                    }

                    table.Append(row);
                }

                Debug.WriteLine($"Added {numTableRows} data rows to table with {actualColumnCount} columns, each {columnWidth} DXA wide");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error in CreateTransposedTable: {ex.Message}");
            }
        }

        private string GetGridRowHeader(int rowIndex)
        {
            // Map grid row indices to meaningful headers
            // We need to adjust the mapping since we're removing N° but keeping Type N°Zone
            return rowIndex switch
            {
                0 => "N°",              // This will be skipped/removed
                1 => "Type N°Zone",     // This should be KEPT as first column
                2 => "Libellé de zone",
                3 => "Point sollicité",
                4 => "Libellé du point",
                5 => "Fonction(s) SMSI",
                6 => "Résultats Non-Correct",
                _ => $"Colonne {rowIndex + 1}"
            };
        }


        private Word.TableCell CreateTableCell2(string text, bool isHeader, int width, int rowIndex = -1, int colIndex = -1)
        {
            Word.TableCell cell = new Word.TableCell();

            Word.TableCellProperties cellProperties = new Word.TableCellProperties(
                new Word.TableCellWidth()
                {
                    Type = Word.TableWidthUnitValues.Dxa,
                    Width = width.ToString()
                },
                new Word.TableCellBorders(
                    new Word.TopBorder() { Val = Word.BorderValues.Single, Size = 4 },
                    new Word.BottomBorder() { Val = Word.BorderValues.Single, Size = 4 },
                    new Word.LeftBorder() { Val = Word.BorderValues.Single, Size = 4 },
                    new Word.RightBorder() { Val = Word.BorderValues.Single, Size = 4 }
                ),
                new Word.TableCellVerticalAlignment() { Val = Word.TableVerticalAlignmentValues.Center },
                new Word.Shading() { Fill = isHeader ? "DDDDDD" : "FFFFFF" } // Gray header, white content
            );
            cell.AppendChild(cellProperties);

            Word.Paragraph paragraph = new Word.Paragraph();
            Word.ParagraphProperties paragraphProperties = new Word.ParagraphProperties(
                new Word.SpacingBetweenLines() { After = "0", Line = "240", LineRule = Word.LineSpacingRuleValues.Auto },
                new Word.Justification() { Val = Word.JustificationValues.Center } // Center alignment for all cells
            );
            paragraph.AppendChild(paragraphProperties);

            // Check if this is the "Résultats" column and handle checkbox symbols
            if (colIndex >= 0 && rowIndex >= 0 && IsResultsColumn(colIndex) && (text.Contains("☑") || text.Contains("☐")))
            {
                CreateCheckboxSymbolsContent(paragraph, text);
            }
            else
            {
                // Regular text content
                Word.Run run = new Word.Run();
                Word.RunProperties runProperties = new Word.RunProperties();

                if (isHeader)
                {
                    runProperties.Append(new Word.Bold());
                }

                runProperties.Append(new Word.FontSize() { Val = "20" });
                runProperties.Append(new Word.RunFonts() { Ascii = "Arial" });

                run.AppendChild(runProperties);
                run.AppendChild(new Word.Text(text));

                paragraph.AppendChild(run);
            }

            cell.AppendChild(paragraph);
            return cell;
        }

        private bool IsResultsColumn(int colIndex)
        {
            // The "Résultats" column is now at index 5 (since we removed N° column)
            return colIndex == 5;
        }

        private void CreateCheckboxSymbolsContent(Word.Paragraph paragraph, string checkboxData)
        {
            var checkboxes = checkboxData.Split(new[] { " | " }, StringSplitOptions.RemoveEmptyEntries);

            for (int i = 0; i < checkboxes.Length; i++)
            {
                if (i > 0)
                {
                    // Add space between checkboxes
                    var spaceRun = new Word.Run(new Word.Text(" "));
                    var spaceProps = new Word.RunProperties(
                        new Word.RunFonts() { Ascii = "Arial" },
                        new Word.FontSize() { Val = "20" }
                    );
                    spaceRun.PrependChild(spaceProps);
                    paragraph.AppendChild(spaceRun);
                }

                string checkbox = checkboxes[i].Trim();

                // Determine if checked or unchecked based on symbol
                bool isChecked = checkbox == "☑";
                string symbol = isChecked ? "☑" : "☐";
                string fontSize = isChecked ? "22" : "36"; // Conditional font size

                var checkRun = new Word.Run(
                    new Word.Text(symbol) { Space = SpaceProcessingModeValues.Preserve }
                );

                var checkProps = new Word.RunProperties(
                    new Word.RunFonts() { Ascii = "Segoe UI Symbol" },
                    new Word.FontSize() { Val = fontSize }
                );
                checkRun.PrependChild(checkProps);

                paragraph.AppendChild(checkRun);
            }
        }
        private void Button_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Mouse.OverrideCursor = Cursors.Wait;

                // Use project path from database (Affairs folder)
                string affairsPathOpen = ProjectPathHelper.GetProjectAffairsPath();
                if (string.IsNullOrWhiteSpace(affairsPathOpen))
                {
                    MessageBox.Show("Aucun chemin de projet (Affaires) enregistré. Créez d'abord le dossier projet via Paramètres > Répertoire (Modèle).",
                        "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
                string pvrtFolderPath = ProjectPathHelper.GetPVRTDocumentsFolder(affairsPathOpen);
                if (string.IsNullOrWhiteSpace(pvrtFolderPath))
                {
                    MessageBox.Show("Impossible de déterminer le dossier PVRT.", "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                // Create PVRT folder if it doesn't exist
                if (!Directory.Exists(pvrtFolderPath))
                {
                    Directory.CreateDirectory(pvrtFolderPath);
                }

                // Get current time information
                DateTime currentTime = DateTime.Now;
                DateTime oneMinuteAgo = currentTime.AddMinutes(-1);

                // Get project details for more specific search
                var details = ParseProjectDetails();
                if (!details.TryGetValue("Project Name", out string projectName))
                {
                    projectName = "*";
                }
                if (!details.TryGetValue("ProjectCity", out string projectCity))
                {
                    projectCity = "*";
                }

                // Create search pattern based on project details
                string searchPattern = $"PVRT SSI-A-{projectName}-{projectCity}-*.docx";
                string[] allPvrtFiles = Directory.GetFiles(pvrtFolderPath, searchPattern);

                // If no specific files found, search for any PVRT document
                if (allPvrtFiles.Length == 0)
                {
                    searchPattern = "PVRT SSI-A-*.docx";
                    allPvrtFiles = Directory.GetFiles(pvrtFolderPath, searchPattern);
                }

                // Filter files created in the last minute
                var recentFiles = allPvrtFiles
                    .Where(file =>
                    {
                        var creationTime = File.GetCreationTime(file);
                        return creationTime >= oneMinuteAgo && creationTime <= currentTime;
                    })
                    .OrderByDescending(file => File.GetCreationTime(file))
                    .ToList();

                string documentToOpen;

                if (recentFiles.Count > 0)
                {
                    // Open the most recent document from the last minute
                    documentToOpen = recentFiles.First();
                    string fileName = System.IO.Path.GetFileName(documentToOpen);
                    MessageBox.Show($"Document d'ouverture créé.\n{fileName}",
                                  "Document récent trouvé", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                else
                {


                    // Store the current files to identify the newly created one
                    var filesBeforeCreation = Directory.GetFiles(pvrtFolderPath, "PVRT SSI-A-*.docx")
                                                      .Select(f => new FileInfo(f))
                                                      .OrderByDescending(f => f.CreationTime)
                                                      .FirstOrDefault();

                    // Create the new document
                    CreateDocument();

                    // Find the newly created file
                    var filesAfterCreation = Directory.GetFiles(pvrtFolderPath, "PVRT SSI-A-*.docx")
                                                     .Select(f => new FileInfo(f))
                                                     .OrderByDescending(f => f.CreationTime)
                                                     .ToList();

                    if (filesAfterCreation.Count > 0)
                    {
                        // If we had files before, find the newest one that wasn't there before
                        if (filesBeforeCreation != null)
                        {
                            var newFile = filesAfterCreation.FirstOrDefault(f =>
                                f.CreationTime > filesBeforeCreation.CreationTime ||
                                f.FullName != filesBeforeCreation.FullName);

                            documentToOpen = newFile?.FullName ?? filesAfterCreation.First().FullName;
                        }
                        else
                        {
                            documentToOpen = filesAfterCreation.First().FullName;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Failed to create new document.", "Error",
                                      MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }
                }

                // Open the document with the default application
                if (File.Exists(documentToOpen))
                {
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = documentToOpen,
                        UseShellExecute = true
                    });

                    Debug.WriteLine($"Opened document: {documentToOpen}");
                }
                else
                {
                    MessageBox.Show("Document not found after creation.", "Error",
                                  MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error opening document: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }
        }
        private void CreateDocument()
        {
            try
            {
                Mouse.OverrideCursor = Cursors.Wait;

                // Get the current project directory
                string projectDirectory = Directory.GetCurrentDirectory();

                // Search for the PVRT file with the specific pattern
                string searchPattern = "PVRT SSI-A-*-*-*-IND.A.docx";
                string[] foundFiles = Directory.GetFiles(projectDirectory, searchPattern, SearchOption.AllDirectories);

                if (foundFiles.Length == 0)
                {
                    MessageBox.Show("PVRT document not found. Please ensure the file exists with the format: 'PVRT SSI-A-NOM DU SITE-VILLE-DATE-IND.A.docx'",
                                  "File Not Found", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Get the first matching file (template)
                string pvrtTemplatePath = foundFiles[0];
                var details = ParseProjectDetails();
                var ccfdetails = ParseCCFDetails();

                // Get the required values for the new filename with proper fallbacks
                if (!details.TryGetValue("Project Name", out string projectName))
                {
                    projectName = "UNKNOWN_PROJECT"; // Default value
                }

                // FIXED: Use correct key name "ProjectCity" instead of "ProjectCity"
                if (!details.TryGetValue("ProjectCity", out string projectCity))
                {
                    // Try alternative key names
                    if (!details.TryGetValue("ProjectCity", out projectCity))
                    {
                        projectCity = "UNKNOWN_CITY"; // Default value instead of error
                        Debug.WriteLine("ProjectCity not found in details, using default");
                    }
                }

                // Get current date and selected index
                string currentDate = DateTime.Now.ToString("dd-MM-yyyy");
                string selectedIndex = _indexComboBox.SelectedItem?.ToString() ?? "A";

                // Clean up the selected index
                if (selectedIndex.Contains(":"))
                {
                    selectedIndex = selectedIndex.Split(':').Last().Trim();
                }

                if (selectedIndex.StartsWith("Indice "))
                {
                    selectedIndex = selectedIndex.Substring(7);
                }

                // Use project path from database (Affairs folder)
                string affairsPathBtn = ProjectPathHelper.GetProjectAffairsPath();
                if (string.IsNullOrWhiteSpace(affairsPathBtn))
                {
                    MessageBox.Show("Aucun chemin de projet (Affaires) enregistré. Créez d'abord le dossier projet via Paramètres > Répertoire (Modèle).",
                        "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
                string pvrtFolderPath = ProjectPathHelper.GetPVRTDocumentsFolder(affairsPathBtn);
                if (string.IsNullOrWhiteSpace(pvrtFolderPath))
                {
                    MessageBox.Show("Impossible de déterminer le dossier PVRT.", "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
                Directory.CreateDirectory(pvrtFolderPath);

                // Generate filename
                string baseFileName = $"PVRT SSI-A-{projectName}-{projectCity}-{currentDate}-IND.{selectedIndex}";
                string newFileName = $"{baseFileName}.docx";
                string newFilePath = System.IO.Path.Combine(pvrtFolderPath, newFileName);

                // Handle duplicates
                int counter = 1;
                while (File.Exists(newFilePath))
                {
                    newFileName = $"{baseFileName} ({counter}).docx";
                    newFilePath = System.IO.Path.Combine(pvrtFolderPath, newFileName);
                    counter++;
                }

                // Copy template
                File.Copy(pvrtTemplatePath, newFilePath, false);

                // Process document
                using (WordprocessingDocument doc = WordprocessingDocument.Open(newFilePath, true))
                {
                    if (doc.MainDocumentPart == null)
                    {
                        MessageBox.Show("The PVRT document is corrupted - MainDocumentPart is missing", "Error",
                                      MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }

                    Body body = doc.MainDocumentPart.Document.Body;
                    if (body == null)
                    {
                        MessageBox.Show("The PVRT document is corrupted - Body is missing", "Error",
                                      MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }

                    // FIXED: Consistent error handling for all TryGetValue calls
                    string projectComplement = GetSafeValue(details, "Complement", " ");
                    string projectRue = GetSafeValue(details, "Rue", " ");
                    string projectPC = GetSafeValue(details, "ProjectPostalCode", " ");
                    string ownerComplement = GetSafeValue(details, "OwnerComplement", " ");
                    string ownerRue = GetSafeValue(details, "OwnerRue", " ");
                    string filenumber = GetSafeValue(details, "FileNumber", " ");
                    string ownerName = GetSafeValue(details, "OwnerName", " ");
                    string ownerCity = GetSafeValue(details, "OwnerCity", " ");
                    string ownerPC = GetSafeValue(details, "OwnerPostalCode", " ");
                    string work = GetSafeValue(details, "Work", " ");
                    string clientName = GetSafeValue(details, "ClientName", " ");

                    // Perform text replacements with safe values
                    ReplaceTextInEntireDocument(doc, "ProjectComplement", projectComplement);
                    ReplaceTextInEntireDocument(doc, "ProjectRue", projectRue);
                    ReplaceTextInEntireDocument(doc, "ProjectName", projectName ?? " ");
                    ReplaceTextInEntireDocument(doc, "ProjectCity", projectCity ?? " ");
                    ReplaceTextInEntireDocument(doc, "ProjectPC", projectPC);
                    ReplaceTextInEntireDocument(doc, "OwnerComplement", ownerComplement);
                    ReplaceTextInEntireDocument(doc, "OwnerRue", ownerRue);
                    ReplaceTextInEntireDocument(doc, "FileNumber", filenumber);
                    ReplaceTextInEntireDocument(doc, "OwnerName", ownerName);
                    ReplaceTextInEntireDocument(doc, "OwnerCity", ownerCity);
                    ReplaceTextInEntireDocument(doc, "OwnerPC", ownerPC);
                    ReplaceTextInEntireDocument(doc, "ProjectDesignation", work);
                    ReplaceTextInEntireDocument(doc, "Selected", selectedIndex);
                    ReplaceTextInAllHeaders(doc, "ClientName", clientName);
                    ReplaceTextInAllHeaders(doc, "FileNumber", "Dossier N°" + filenumber);
                    string selectedDescriptionDate = DescriptionDatePicker.SelectedDate?.ToString("dd/MM/yyyy");
                    string selectedSDMSDate = SDMSDatePicker.SelectedDate?.ToString("dd/MM/yyyy");
                    ReplaceTextInEntireDocument(doc, "SDMSTEXT", SDMSTextBox.Text);
                    ReplaceTextInEntireDocument(doc, "SDMSDate", selectedSDMSDate);
                    ReplaceTextInEntireDocument(doc, "DocumentDate", selectedDescriptionDate);
                    ReplaceTextInEntireDocument(doc, "DescriptiveText", DescriptionTextBox.Text);
                    ReplaceTextInEntireDocument(doc, "SecurityText", SecurityTextBox.Text);
                    ReplaceTextInEntireDocument(doc, "ControlText", ControlTextBox.Text);

                    string selectedUserName = UserCombobox.SelectedItem?.ToString();
                    if (string.IsNullOrEmpty(selectedUserName))
                    {
                        selectedUserName = UserCombobox.Text;
                    }
                    if (!string.IsNullOrEmpty(selectedUserName))
                    {
                        if (selectedUserName.Contains(":"))
                        {
                            selectedUserName = selectedUserName.Split(':').Last().Trim();
                        }
                        ReplaceTextInEntireDocument(doc, "NameOfUser", selectedUserName);
                    }
                    else
                    {
                        ReplaceTextInEntireDocument(doc, "NameOfUser", " ");
                    }

                    // Handle visit date
                    string visitDate = DatePicker2.Text.Trim();
                    if (!string.IsNullOrEmpty(visitDate) && visitDate != "dd/mm/yyyy")
                    {
                        ReplaceTextInEntireDocument(doc, "DateOfVisit", visitDate);
                    }
                    else
                    {
                        ReplaceTextInEntireDocument(doc, "DateOfVisit", " ");
                    }

                    // Today's date
                    string todayDate = DateTime.Now.ToString("dd/MM/yyyy");
                    ReplaceTextInEntireDocument(doc, "TodayDate", todayDate);

                    // FIXED: Safe CCF details handling
                    string ZDA = GetSafeValue(ccfdetails, "ZDA", "0");
                    string ZDM = GetSafeValue(ccfdetails, "ZDM", "0");
                    string ZA = GetSafeValue(ccfdetails, "ZA", "0");
                    string ZC = GetSafeValue(ccfdetails, "ZC", "0");
                    string ZF = GetSafeValue(ccfdetails, "ZF", "0");
                    string CCFIndex = GetSafeValue(ccfdetails, "Selected Index", "A");
                    var lastDocDate = GetLastDocumentDate();
                    string CCFDate = lastDocDate?.ToString("dd/MM/yyyy") ?? "No document found";

                    ReplaceTextInEntireDocument(doc, "CCFIndex", CCFIndex);
                    ReplaceTextInEntireDocument(doc, "YahanpeDateAigi", CCFDate);

                    ReplaceTextInEntireDocument(doc, "ZDANumber", ZDA);
                    ReplaceTextInEntireDocument(doc, "ZDMNumber", ZDM);
                    ReplaceTextInEntireDocument(doc, "ZANumber", ZA);
                    ReplaceTextInEntireDocument(doc, "ZCNumber", ZC);
                    ReplaceTextInEntireDocument(doc, "ZFNumber", ZF);


                    // Handle equipment text boxes
                    ReplaceTextInEntireDocument(doc, "ECSText", ECSTextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "CMSIText", CMSITextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "DCSText", DCSTextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "DCMRText", DCMRTextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "SSSText", SSSTextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "BAASPrText", BAASPrTextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "BAASMaText", BAASMaTextBox.Text.Trim() ?? "Sans Objet");
                    ReplaceTextInEntireDocument(doc, "EA4Text", EA4TextBox.Text.Trim() ?? "Sans Objet");

                    // Replace checkboxes
                    ReplaceCheckBox(doc, "InstallationCheckBox", InstallationCheckBox.IsChecked == true, " Installation neuve");

                    // FIXED: Safe CCF checkbox handling
                    bool dagsChecked = ccfdetails.ContainsKey("DAGS") && ccfdetails["DAGS"] == "1";
                    bool dvafChecked = ccfdetails.ContainsKey("DVAF") && ccfdetails["DVAF"] == "1";

                    ReplaceCheckBox(doc, "DAGSCheckBox", dagsChecked, " D.A.G.S.(Diffuseurs d'Alarme Générale Séléctive)");
                    ReplaceCheckBox(doc, "DVAFCheckBox", dvafChecked, " D.V.A.F.(Diffuseurs Visuels d'Alarme Feu)");

                    ReplaceCheckBox(doc, "ModificationCheckBox", ModificationCheckBox.IsChecked == true, " Modification");
                    ReplaceCheckBox(doc, "ExtensionCheckBox", ExtensionCheckBox.IsChecked == true, " Extension");
                    ReplaceCheckBox(doc, "CheckBox10", SansRemarqueRadioButton.IsChecked == true, " Sans remarque particulière");
                    ReplaceCheckBox(doc, "CheckBox11", AvecRadioButton.IsChecked == true, " Avec les remarques suivantes");
                    ReplaceCheckBox2(doc, "Fifth", FifthCheckBox.IsChecked == true, " Conventionnel");
                    ReplaceCheckBox2(doc, "Sixth", SixthCheckBox.IsChecked == true, " Adressable");
                    ReplaceCheckBox2(doc, "Seventh", SeventhCheckBox.IsChecked == true, " Conventionnel");
                    ReplaceCheckBox2(doc, "Eight", EightCheckBox.IsChecked == true, " Adressable");
                    ReplaceCheckBox(doc, "FirstCheckbox", FirstCheckBox.IsChecked == true, " Annexe B de la norme NF S61-932 (ed. 07-2025) - Règle d'installation des SMSI");
                    ReplaceCheckBox(doc, "SecondCheckbox", SecondCheckBox.IsChecked == true, " Paragraphe 4.4 de la norme NF S61-970 (ed. février 2013+amendement A1 mai 2017)");
                    ReplaceCheckBox(doc, "ThirdCheckbox", ThirdCheckBox.IsChecked == true, " Création du dossier d'identité (selon répertooire défini au paragraphe 14 de la norme NF61-932)");
                    ReplaceCheckBox(doc, "FourthCheckbox", FourthCheckBox.IsChecked == true, " Mise à jour du dossier d'identité (recueil existant suivant organisation préétablie)");

                    ReplaceCategoryAndTypeCheckboxes(doc, ccfdetails);
                    ReplaceParticipantsTable(doc);
                    ReplaceFunctionEvacuationContent(doc, FunctionEvacuationCheckBox.IsChecked == true);
                    ReplaceFunctionCompartimentageContent(doc, FunctionCompartimentageCheckBox.IsChecked == true);
                    ReplaceFunctionDesenfumageContent(doc, FunctionDesenfumageCheckBox.IsChecked == true);
                    ReplaceFunctionDetectionContent(doc, FunctionDetectionCheckBox.IsChecked == true);
                    ReplaceCorrelationTableWithGridData(doc);
                    // ADD THIS LINE to replace the remarks table
                    ReplaceRemarksTableInDocument(doc);
                    ReplaceControlSourcesContent(doc, ControlSourcesCheckBox.IsChecked == true);
                    ReplaceSystemSecurityContent(doc, SystemSecurityCheckBox.IsChecked == true);
                    ReplaceAudibilityContent(doc, AudibilityCheckBox.IsChecked == true);
                    ReplaceIntelligibilityContent(doc, InteligabilityCheckBox.IsChecked == true);
                    ReplaceFTSSectionContent(doc);
                    doc.MainDocumentPart.Document.Save();
                }

                MessageBox.Show($"PVRT document successfully processed and saved in PVRT folder:\n{newFilePath}", "Success",
                              MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error processing PVRT document: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }
        }
        private void ReplaceFTSSectionContent(WordprocessingDocument doc)
        {
            try
            {
                var body = doc.MainDocumentPart.Document.Body;

                // Find all paragraphs containing the FTSSection placeholder
                var paragraphs = body.Descendants<Word.Paragraph>()
                                     .Where(p => p.InnerText.Contains("FTSSection"))
                                     .ToList();

                foreach (var paragraph in paragraphs)
                {
                    // Clear the paragraph content
                    paragraph.RemoveAllChildren<Word.Run>();

                    // Add all formatted FTS contents
                    AddAllFormattedFTSContent(paragraph, doc.MainDocumentPart);
                }

                // Also check for FTSSection in headers and footers
                ReplaceFTSSectionInHeadersAndFooters(doc);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing FTS section: {ex.Message}");
            }
        }
        public void ResetFTSEntries()
        {
            _ftsEntries.Clear();
            _currentFTSNumber = 1;
            ClearFTSForm();

            // You can call this method when loading a new project or when needed
            Debug.WriteLine("FTS entries reset");
        }

        private void AddAllFormattedFTSContent(Word.Paragraph paragraph, MainDocumentPart mainPart)
        {
            try
            {
                if (!_ftsEntries.Any())
                {
                    // If no FTS entries, add a default message
                    var defaultMessage = new Word.Paragraph(
                        new Word.ParagraphProperties(
                            new Word.Justification() { Val = Word.JustificationValues.Left } // Left align
                        )
                    );
                    var defaultRun = new Word.Run(
                        new Word.RunProperties(
                            new Word.RunFonts() { Ascii = "Arial" },
                            new Word.FontSize() { Val = "20" }
                        ),
                        new Word.Text("Aucun FTS ajouté.")
                    );
                    defaultMessage.Append(defaultRun);
                    paragraph.InsertBeforeSelf(defaultMessage);
                    paragraph.Remove();
                    return;
                }

                Word.Paragraph lastParagraph = null;

                foreach (var ftsEntry in _ftsEntries)
                {
                    var ftsContent = CreateFormattedFTSParagraph(ftsEntry, mainPart);

                    if (lastParagraph == null)
                    {
                        // First FTS - insert before the placeholder and remove placeholder
                        paragraph.InsertBeforeSelf(ftsContent);
                    }
                    else
                    {
                        // Subsequent FTS - insert after the last FTS paragraph
                        lastParagraph.InsertAfterSelf(ftsContent);
                    }

                    lastParagraph = ftsContent;
                }

                // Remove the original placeholder paragraph after adding all FTS entries
                paragraph.Remove();

                Debug.WriteLine($"Successfully replaced FTSSection with {_ftsEntries.Count} FTS entries");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error adding formatted FTS content: {ex.Message}");

                // Fallback: simple text replacement
                string fallbackText = $"FTS sections ({_ftsEntries.Count} entries) - Erreur de formatage";
                var fallbackRun = new Word.Run(new Word.Text(fallbackText));
                paragraph.Append(fallbackRun);
            }
        }

        private Word.Paragraph CreateFormattedFTSParagraph(FTSEntry ftsEntry, MainDocumentPart mainPart)
        {
            // Create paragraph with left indentation of 1.27 cm and left alignment
            var paragraphProperties = new Word.ParagraphProperties(
                new Word.Indentation() { Left = "720" }, // 1.27 cm left indent
                new Word.Justification() { Val = Word.JustificationValues.Left } // Left align
            );

            var ftsContent = new Word.Paragraph(paragraphProperties);

            // FTS n°X line (underlined instead of bold)
            var ftsNumberRun = new Word.Run(
                new Word.RunProperties(
                    new Word.RunFonts() { Ascii = "Arial" },
                    new Word.FontSize() { Val = "20" }, // 10pt
                    new Word.Underline() { Val = Word.UnderlineValues.Single } // Underline instead of bold
                ),
                new Word.Text($"FTS n°{ftsEntry.Number} :")
            );
            ftsContent.Append(ftsNumberRun);
            ftsContent.Append(new Word.Run(new Word.Break())); // Line break

            // Situation line
            var situationRun = new Word.Run(
                new Word.RunProperties(
                    new Word.RunFonts() { Ascii = "Arial" },
                    new Word.FontSize() { Val = "20" }
                ),
                new Word.Text($"Situation : {ftsEntry.Situation}")
            );
            ftsContent.Append(situationRun);
            ftsContent.Append(new Word.Run(new Word.Break()));

            // Définition du foyer line
            var definitionRun = new Word.Run(
                new Word.RunProperties(
                    new Word.RunFonts() { Ascii = "Arial" },
                    new Word.FontSize() { Val = "20" }
                ),
                new Word.Text($"Définition du foyer : {ftsEntry.Definition}")
            );
            ftsContent.Append(definitionRun);
            ftsContent.Append(new Word.Run(new Word.Break()));

            // Résultat line (multi-part)
            var resultatRun1 = new Word.Run(
                new Word.RunProperties(
                    new Word.RunFonts() { Ascii = "Arial" },
                    new Word.FontSize() { Val = "20" }
                ),
                new Word.Text("Résultat : Concluant, obtention de l'alarme feu du détecteur ZDA:  ")
            );
            ftsContent.Append(resultatRun1);

            // ZDA number (bold)
            var zdaRun = new Word.Run(
                new Word.RunProperties(
                    new Word.RunFonts() { Ascii = "Arial" },
                    new Word.FontSize() { Val = "20" },
                    new Word.Bold()
                ),
                new Word.Text(ftsEntry.ResultatXX)
            );
            ftsContent.Append(zdaRun);

            // Middle part
            var resultatRun2 = new Word.Run(
                new Word.RunProperties(
                    new Word.RunFonts() { Ascii = "Arial" },
                    new Word.FontSize() { Val = "20" }
                ),
                new Word.Text("  – adresse: ")
            );
            ftsContent.Append(resultatRun2);

            // Address (bold)
            var addressRun = new Word.Run(
                new Word.RunProperties(
                    new Word.RunFonts() { Ascii = "Arial" },
                    new Word.FontSize() { Val = "20" },
                    new Word.Bold()
                ),
                new Word.Text(ftsEntry.ResultatYYYYY)
            );
            ftsContent.Append(addressRun);

            // Final part
            var resultatRun3 = new Word.Run(
                new Word.RunProperties(
                    new Word.RunFonts() { Ascii = "Arial" },
                    new Word.FontSize() { Val = "20" }
                ),
                new Word.Text($", avant fin de combustion complète du foyer (temps de déclenchement indicatif = {ftsEntry.CombustionTime} après allumage).")
            );
            ftsContent.Append(resultatRun3);

            // Add extra line break between FTS entries (except for the last one)
            if (ftsEntry.Number < _ftsEntries.Count)
            {
                ftsContent.Append(new Word.Run(new Word.Break()));
                ftsContent.Append(new Word.Run(new Word.Break()));
            }

            return ftsContent;
        }

        private void ReplaceFTSSectionInHeadersAndFooters(WordprocessingDocument doc)
        {
            try
            {
                // Replace in headers
                foreach (var headerPart in doc.MainDocumentPart.HeaderParts)
                {
                    var header = headerPart.Header;
                    var headerParagraphs = header.Descendants<Word.Paragraph>()
                                                .Where(p => p.InnerText.Contains("FTSSection"))
                                                .ToList();

                    foreach (var paragraph in headerParagraphs)
                    {
                        // For headers, we might want simpler content or just remove it
                        paragraph.RemoveAllChildren<Word.Run>();
                        var run = new Word.Run(new Word.Text("FTS Section"));
                        paragraph.Append(run);
                    }

                    if (headerParagraphs.Any())
                    {
                        header.Save();
                    }
                }

                // Replace in footers
                foreach (var footerPart in doc.MainDocumentPart.FooterParts)
                {
                    var footer = footerPart.Footer;
                    var footerParagraphs = footer.Descendants<Word.Paragraph>()
                                                .Where(p => p.InnerText.Contains("FTSSection"))
                                                .ToList();

                    foreach (var paragraph in footerParagraphs)
                    {
                        // For footers, we might want simpler content or just remove it
                        paragraph.RemoveAllChildren<Word.Run>();
                        var run = new Word.Run(new Word.Text("FTS Section"));
                        paragraph.Append(run);
                    }

                    if (footerParagraphs.Any())
                    {
                        footer.Save();
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing FTS section in headers/footers: {ex.Message}");
            }
        }
        private void AjouterFTSButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Get current values from UI controls
                string situation = SituationTextBox?.Text?.Trim() ?? "";
                string definition = DefinationComboBox?.SelectedItem?.ToString() ?? "Sélectionner...";
                string resultatXX = ResultatXXTextBox?.Text?.Trim() ?? "";
                string resultatYYYYY = ResultatYYYYYTextBox?.Text?.Trim() ?? "";
                string combustionTime = CombustionTextBox?.Text?.Trim() ?? "";

                // Clean up definition
                if (definition.Contains(":"))
                {
                    definition = definition.Split(':').Last().Trim();
                }

                // Validate that required fields are filled
                if (string.IsNullOrWhiteSpace(situation) ||
                    string.IsNullOrWhiteSpace(resultatXX) ||
                    string.IsNullOrWhiteSpace(resultatYYYYY))
                {
                    MessageBox.Show("Veuillez remplir tous les champs obligatoires (Situation, Résultat XX et YYYYY).",
                                  "Champs manquants", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Create and store the FTS entry
                var ftsEntry = new FTSEntry
                {
                    Number = _currentFTSNumber,
                    Situation = situation,
                    Definition = definition,
                    ResultatXX = resultatXX,
                    ResultatYYYYY = resultatYYYYY,
                    CombustionTime = combustionTime
                };

                _ftsEntries.Add(ftsEntry);

                // Clear the form for next entry
                ClearFTSForm();

                // Increment FTS number for next entry
                _currentFTSNumber++;

                // Show success message
                MessageBox.Show($"FTS n°{ftsEntry.Number} ajouté avec succès!\nVous pouvez ajouter un autre FTS ou créer le document.",
                              "FTS Ajouté", MessageBoxButton.OK, MessageBoxImage.Information);

                Debug.WriteLine($"FTS entry added: {ftsEntry.Number} - Total entries: {_ftsEntries.Count}");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur lors de l'ajout du FTS: {ex.Message}", "Erreur",
                              MessageBoxButton.OK, MessageBoxImage.Error);
                Debug.WriteLine($"Error in AjouterFTSButton_Click: {ex.Message}");
            }
        }

        private void ClearFTSForm()
        {
            // Clear all text boxes
            SituationTextBox.Text = "";
            ResultatXXTextBox.Text = "xx";
            ResultatYYYYYTextBox.Text = "yyyyy";
            CombustionTextBox.Text = "1:35";

            // Reset combobox to default
            if (DefinationComboBox != null && DefinationComboBox.Items.Count > 0)
            {
                DefinationComboBox.SelectedIndex = 0;
            }
        }
        private void TextBox_GotFocus(object sender, RoutedEventArgs e)
        {
            TextBox tb = sender as TextBox;
            if (tb != null)
            {
                // Optional: Clear placeholder text if it’s default
                if (tb.Text == "1:35" || tb.Text == "xx" || tb.Text == "yyyyy")
                    tb.Clear();

                tb.SelectAll(); // Select existing text for convenience
            }
        }

        private void TextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            TextBox tb = sender as TextBox;
            if (tb != null)
            {
                // Restore placeholder if empty
                if (string.IsNullOrWhiteSpace(tb.Text))
                {
                    if (tb.Name == "CombustionTextBox")
                        tb.Text = "1:35";
                    else if (tb.Name == "ResultatXXTextBox")
                        tb.Text = "xx";
                    else if (tb.Name == "ResultatYYYYYTextBox")
                        tb.Text = "yyyyy";
                }


            }
        }
        private DateTime? GetLastDocumentDate()
        {
            try
            {
                string basePath = System.IO.Path.Combine(Directory.GetCurrentDirectory(), "COSSI");

                if (!Directory.Exists(basePath))
                    return null;

                // Get all date folders (yyyy-MM-dd)
                var dateFolders = Directory.GetDirectories(basePath);

                if (dateFolders.Length == 0)
                    return null;

                // Find the most recent date folder
                var latestFolder = dateFolders
                    .Select(folder => new
                    {
                        Path = folder,
                        Name = System.IO.Path.GetFileName(folder),
                        Date = DateTime.TryParseExact(
                            System.IO.Path.GetFileName(folder),
                            "yyyy-MM-dd",
                            System.Globalization.CultureInfo.InvariantCulture,
                            System.Globalization.DateTimeStyles.None,
                            out DateTime parsedDate
                        ) ? parsedDate : (DateTime?)null
                    })
                    .Where(x => x.Date != null)
                    .OrderByDescending(x => x.Date)
                    .FirstOrDefault();

                if (latestFolder == null)
                    return null;

                // Check for files in the latest folder (inside "CCF + correlation table")
                string innerPath = System.IO.Path.Combine(latestFolder.Path, "CCF + correlation table");
                if (!Directory.Exists(innerPath))
                    return latestFolder.Date;

                var files = Directory.GetFiles(innerPath, "*.docx");
                if (files.Length == 0)
                    return latestFolder.Date;

                // Return the latest file's creation date (or fallback to folder date)
                var latestFile = files.OrderByDescending(f => File.GetCreationTime(f)).First();
                return File.GetCreationTime(latestFile);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error fetching last document date:\n{ex.Message}",
                                "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return null;
            }
        }
        // Add this class definition at the top of your file with other classes
        public class RemarkEntry
        {
            public string Number { get; set; }
            public string Zone { get; set; }
            public string Commentaire { get; set; }
        }

        private void ReplaceRemarksTableInDocument(WordprocessingDocument doc)
        {
            try
            {
                var body = doc.MainDocumentPart.Document.Body;

                // Get data from the grid - now filtered by checked checkboxes
                var remarksData = GetRemarksDataFromGrid();

                // Try to find and replace existing table
                var existingTable = FindRemarksTable(body);

                if (existingTable != null)
                {
                    // Replace the existing table content
                    ReplaceRemarksTableContent(existingTable, remarksData);
                    Debug.WriteLine("Successfully replaced existing remarks table");
                }
                else
                {
                    // Create a new table after the "Remarques" heading
                    CreateNewRemarksTable(body, remarksData);
                    Debug.WriteLine("Created new remarks table");
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing remarks table: {ex.Message}");
            }
        }

        private List<RemarkEntry> GetRemarksDataFromGrid()
        {
            var remarksData = new List<RemarkEntry>();

            try
            {
                if (RemarksGrid == null)
                {
                    Debug.WriteLine("RemarksGrid is null");
                    return remarksData;
                }

                // Get ZDA and ZDM counts to determine total number of columns
                int zdaCount = GetZDACountFromCCF();
                int zdmCount = GetZDMCountFromCCF();
                int totalColumns = zdaCount + zdmCount;

                Debug.WriteLine($"ZDA Count: {zdaCount}, ZDM Count: {zdmCount}, Total Columns: {totalColumns}");

                // Get the Commentaire row data
                var commentaireData = GetCommentaireRowData(totalColumns);

                // Get which columns have "Résultats Non-Correct" checked
                var checkedColumns = GetCheckedResultColumns(totalColumns);
                Debug.WriteLine($"Found {checkedColumns.Count} checked columns");

                // Create remark entries only for columns that have checked checkboxes AND comments
                int remarkNumber = 1;
                foreach (int col in checkedColumns)
                {
                    string comment = col - 1 < commentaireData.Count ? commentaireData[col - 1] : "";

                    // Only add entries that have comments (or even if no comment, but checkbox is checked)
                    if (!string.IsNullOrWhiteSpace(comment) || true) // Include even if no comment, just checkbox checked
                    {
                        string zoneNumber = GenerateZoneNumber(col, zdaCount, zdmCount);

                        remarksData.Add(new RemarkEntry
                        {
                            Number = remarkNumber.ToString(), // Sequential numbering starting from 1
                            Zone = zoneNumber,
                            Commentaire = comment
                        });
                        remarkNumber++;
                    }
                }

                // If no checked columns found, add at least one empty row to maintain table structure
                if (remarksData.Count == 0)
                {
                    remarksData.Add(new RemarkEntry
                    {
                        Number = "1",
                        Zone = "Aucune remarque",
                        Commentaire = "Aucun résultat non-correct sélectionné"
                    });
                }

                Debug.WriteLine($"Retrieved {remarksData.Count} remarks from grid (filtered by checked checkboxes)");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error getting remarks data from grid: {ex.Message}");
            }

            return remarksData;
        }

        private List<int> GetCheckedResultColumns(int totalColumns)
        {
            var checkedColumns = new List<int>();

            try
            {
                int resultsRowIndex = 7; // Results row index (Résultats Non-Correct)

                for (int col = 1; col <= totalColumns; col++)
                {
                    var element = GetChildAtPosition(resultsRowIndex, col);
                    if (element != null)
                    {
                        string content = GetContentFromElement(element);
                        bool isChecked = IsCheckboxChecked(content);

                        if (isChecked)
                        {
                            checkedColumns.Add(col);
                            Debug.WriteLine($"Column {col} has checked checkbox - will be included in remarks");
                        }
                        else
                        {
                            Debug.WriteLine($"Column {col} has unchecked checkbox - will be excluded from remarks");
                        }
                    }
                    else
                    {
                        Debug.WriteLine($"Column {col} - element not found at results row");
                    }
                }

                Debug.WriteLine($"Total checked columns: {checkedColumns.Count}");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error checking result columns: {ex.Message}");
            }

            return checkedColumns;
        }


        private string GenerateZoneNumber(int columnIndex, int zdaCount, int zdmCount)
        {
            // Column indices: 1 to (zdaCount + zdmCount)
            if (columnIndex <= zdaCount)
            {
                return $"ZDA {columnIndex}";
            }
            else
            {
                int zdmIndex = columnIndex - zdaCount;
                return $"ZDM {zdmIndex}";
            }
        }

        private List<string> GetCommentaireRowData(int totalColumns)
        {
            var commentaireData = new List<string>();

            try
            {
                int commentaireRowIndex = 1; // Row index for Commentaire

                for (int col = 1; col <= totalColumns; col++)
                {
                    var element = GetChildAtPosition(commentaireRowIndex, col);
                    if (element != null)
                    {
                        string content = GetContentFromElement(element);
                        commentaireData.Add(content?.Trim() ?? "");
                    }
                    else
                    {
                        commentaireData.Add("");
                        Debug.WriteLine($"Element not found at row {commentaireRowIndex}, column {col}");
                    }
                }

                Debug.WriteLine($"Retrieved {commentaireData.Count} commentaire entries");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error getting commentaire row data: {ex.Message}");
            }

            return commentaireData;
        }

        private void ReplaceRemarksTableContent(Word.Table table, List<RemarkEntry> remarksData)
        {
            try
            {
                // Clear all existing rows
                table.RemoveAllChildren<Word.TableRow>();

                // Create the table with proper structure
                // First row: "Remarques" header (merged cells)
                var remarquesRow = CreateRemarquesHeaderRow();
                table.AppendChild(remarquesRow);

                // Second row: Column headers "N°" and "Commentaire"
                var columnHeaderRow = CreateColumnHeaderRow();
                table.AppendChild(columnHeaderRow);

                // Data rows - only for checked columns
                foreach (var remark in remarksData)
                {
                    var dataRow = CreateRemarksDataRow(remark);
                    table.AppendChild(dataRow);
                }

                Debug.WriteLine($"Replaced remarks table with {remarksData.Count} entries (filtered by checked checkboxes)");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing remarks table content: {ex.Message}");
            }
        }

        // The rest of your methods remain the same...
        private Word.TableRow CreateRemarquesHeaderRow()
        {
            var row = new Word.TableRow();

            // Set row height to 0.5cm (283 DXA - 1cm = 567 DXA, so 0.5cm = 283.5 ≈ 283)
            var rowProperties = new Word.TableRowProperties(
                new Word.TableRowHeight() { Val = 283, HeightType = Word.HeightRuleValues.Exact }
            );
            row.Append(rowProperties);

            // Create single merged cell for "Remarques"
            var remarquesCell = new Word.TableCell();

            var cellProperties = new Word.TableCellProperties(
                new Word.TableCellWidth() { Type = Word.TableWidthUnitValues.Dxa, Width = "10773" },
                new Word.GridSpan() { Val = 2 }, // Merge 2 columns
                new Word.TableCellBorders(
                    new Word.TopBorder() { Val = Word.BorderValues.Single, Size = 8, Color = "000000" },
                    new Word.BottomBorder() { Val = Word.BorderValues.Single, Size = 8, Color = "000000" },
                    new Word.LeftBorder() { Val = Word.BorderValues.Single, Size = 8, Color = "000000" },
                    new Word.RightBorder() { Val = Word.BorderValues.Single, Size = 8, Color = "000000" }
                ),
                new Word.TableCellVerticalAlignment() { Val = Word.TableVerticalAlignmentValues.Center },
                new Word.Shading() { Val = Word.ShadingPatternValues.Clear, Fill = "D9D9D9" } // Grey background
            );
            remarquesCell.Append(cellProperties);

            var paragraph = new Word.Paragraph();
            var paragraphProperties = new Word.ParagraphProperties(
                new Word.Justification() { Val = Word.JustificationValues.Left } // Left aligned
            );
            paragraph.Append(paragraphProperties);

            var run = new Word.Run();
            var runProperties = new Word.RunProperties(
                new Word.Bold(),
                new Word.RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                new Word.FontSize() { Val = "20" },
                new Word.Color() { Val = "000000" }
            );
            run.RunProperties = runProperties;
            run.Append(new Word.Text("Remarques"));

            paragraph.Append(run);
            remarquesCell.Append(paragraph);
            row.Append(remarquesCell);

            return row;
        }

        private Word.TableRow CreateColumnHeaderRow()
        {
            var row = new Word.TableRow();

            // Set row height to 0.5cm
            var rowProperties = new Word.TableRowProperties(
                new Word.TableRowHeight() { Val = 283, HeightType = Word.HeightRuleValues.Exact }
            );
            row.Append(rowProperties);

            // N° column - narrower
            var numberCell = CreateTableCell("N°", true, 850, true);
            row.Append(numberCell);

            // Commentaire column - wider
            var commentCell = CreateTableCell("Commentaire", true, 9095, true);
            row.Append(commentCell);

            return row;
        }

        private Word.TableRow CreateRemarksDataRow(RemarkEntry remark)
        {
            var row = new Word.TableRow();

            // Set row height to 1.7cm (1.7 * 567 = 963.9 ≈ 964)
            var rowProperties = new Word.TableRowProperties(
                new Word.TableRowHeight() { Val = 964, HeightType = Word.HeightRuleValues.Exact }
            );
            row.Append(rowProperties);

            // N° column
            var numberCell = CreateTableCell(remark.Number, false, 850, false);
            row.Append(numberCell);

            // Commentaire column
            var commentCell = CreateTableCell(remark.Commentaire, false, 9095, false);
            row.Append(commentCell);

            return row;
        }

        private Word.TableCell CreateTableCell(string text, bool isHeader, int width, bool isColumnHeader)
        {
            var cell = new Word.TableCell();

            var cellProperties = new Word.TableCellProperties(
                new Word.TableCellWidth() { Type = Word.TableWidthUnitValues.Dxa, Width = width.ToString() },
                new Word.TableCellBorders(
                    new Word.TopBorder() { Val = Word.BorderValues.Single, Size = 4, Color = "000000" },
                    new Word.BottomBorder() { Val = Word.BorderValues.Single, Size = 4, Color = "000000" },
                    new Word.LeftBorder() { Val = Word.BorderValues.Single, Size = 4, Color = "000000" },
                    new Word.RightBorder() { Val = Word.BorderValues.Single, Size = 4, Color = "000000" }
                ),
                new Word.TableCellVerticalAlignment() { Val = Word.TableVerticalAlignmentValues.Center },
                new Word.Shading()
                {
                    Val = Word.ShadingPatternValues.Clear,
                    Fill = isHeader ? "D9D9D9" : "auto"
                }
            );
            cell.Append(cellProperties);

            var paragraph = new Word.Paragraph();

            var justification = new Word.Justification()
            {
                Val = isColumnHeader
                    ? Word.JustificationValues.Center
                    : (width == 850 ? Word.JustificationValues.Center : Word.JustificationValues.Left)
            };

            var paragraphProperties = new Word.ParagraphProperties(
                new Word.SpacingBetweenLines() { Before = "0", After = "0" },
                justification
            );
            paragraph.Append(paragraphProperties);

            var run = new Word.Run();
            var runProperties = new Word.RunProperties(
                new Word.RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                new Word.FontSize() { Val = "20" },
                new Word.Color() { Val = "000000" }
            );

            if (isHeader)
            {
                runProperties.Bold = new Word.Bold();
            }

            run.RunProperties = runProperties;
            run.Append(new Word.Text(text ?? ""));
            paragraph.Append(run);
            cell.Append(paragraph);

            return cell;
        }

        private Word.Table FindRemarksTable(Body body)
        {
            try
            {
                // Get the main document part from the body
                var docPart = (body.Parent as Document)?.MainDocumentPart
                              ?? body.Descendants<Document>().FirstOrDefault()?.MainDocumentPart;

                if (docPart == null)
                {
                    Debug.WriteLine("MainDocumentPart not found for the body.");
                    return null;
                }

                // Find the bookmark named "RemarksTable"
                var bookmarkStart = docPart.Document.Body
                    .Descendants<Word.BookmarkStart>()
                    .FirstOrDefault(b => b.Name == "RemarksTable");

                if (bookmarkStart != null)
                {
                    // 1️⃣ If the bookmark is inside a table
                    var parentTable = bookmarkStart.Ancestors<Word.Table>().FirstOrDefault();
                    if (parentTable != null)
                    {
                        Debug.WriteLine("Found table inside bookmark 'RemarksTable'.");
                        return parentTable;
                    }

                    // 2️⃣ If bookmark is placed before the table, get next table
                    var nextTable = bookmarkStart
                        .ElementsAfter()
                        .OfType<Word.Table>()
                        .FirstOrDefault();

                    if (nextTable != null)
                    {
                        Debug.WriteLine("Found table following bookmark 'RemarksTable'.");
                        return nextTable;
                    }

                    Debug.WriteLine("Bookmark 'RemarksTable' found but no table inside/after it.");
                }
                else
                {
                    Debug.WriteLine("Bookmark 'RemarksTable' not found.");
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error finding remarks table by bookmark: {ex.Message}");
            }

            return null;
        }

        private bool IsRemarksTable(Word.Table table)
        {
            try
            {
                // Check if this table has the remarks table structure
                var rows = table.Elements<Word.TableRow>().ToList();
                if (rows.Count >= 1)
                {
                    var firstRowCells = rows[0].Elements<Word.TableCell>().ToList();
                    if (firstRowCells.Count >= 1) // Could be merged cell
                    {
                        string headerText = string.Join(" ", firstRowCells.Select(c => c.InnerText?.ToLower() ?? ""));
                        return headerText.Contains("remarques");
                    }
                }
            }
            catch
            {
                // If we can't examine the table, return false
            }
            return false;
        }

        private void CreateNewRemarksTable(Body body, List<RemarkEntry> remarksData)
        {
            try
            {
                // Find the "Remarques" heading
                var remarksHeading = body.Descendants<Word.Paragraph>()
                    .FirstOrDefault(p => p.InnerText.Contains("Remarques") || p.InnerText.Contains("REMARQUES"));

                if (remarksHeading == null)
                {
                    Debug.WriteLine("Remarques heading not found - cannot create table");
                    return;
                }

                // Create the remarks table
                var remarksTable = CreateRemarksTable(remarksData);

                // Insert the table after the heading
                body.InsertAfter(remarksTable, remarksHeading);

                Debug.WriteLine("Successfully created new remarks table");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error creating new remarks table: {ex.Message}");
            }
        }

        private Word.Table CreateRemarksTable(List<RemarkEntry> remarksData)
        {
            var table = new Word.Table();

            // Create table properties - 17.49cm width (17.49 * 567 = 9915.83 ≈ 10773 DXA)
            var tableProps = new Word.TableProperties(
                new Word.TableBorders(
                    new Word.TopBorder() { Val = Word.BorderValues.Single, Size = 8, Color = "000000" },
                    new Word.BottomBorder() { Val = Word.BorderValues.Single, Size = 8, Color = "000000" },
                    new Word.LeftBorder() { Val = Word.BorderValues.Single, Size = 8, Color = "000000" },
                    new Word.RightBorder() { Val = Word.BorderValues.Single, Size = 8, Color = "000000" },
                    new Word.InsideHorizontalBorder() { Val = Word.BorderValues.Single, Size = 4, Color = "000000" },
                    new Word.InsideVerticalBorder() { Val = Word.BorderValues.Single, Size = 4, Color = "000000" }
                ),
                new Word.TableWidth() { Type = Word.TableWidthUnitValues.Dxa, Width = "10773" }, // 17.49cm
                new Word.TableLayout() { Type = Word.TableLayoutValues.Fixed },
                new Word.TableLook() { Val = "04A0" }
            );
            table.AppendChild(tableProps);

            // Create "Remarques" header row
            var remarquesRow = CreateRemarquesHeaderRow();
            table.AppendChild(remarquesRow);

            // Create column header row
            var columnHeaderRow = CreateColumnHeaderRow();
            table.AppendChild(columnHeaderRow);

            // Create data rows
            foreach (var remark in remarksData)
            {
                var dataRow = CreateRemarksDataRow(remark);
                table.AppendChild(dataRow);
            }

            return table;
        }




    }
}
