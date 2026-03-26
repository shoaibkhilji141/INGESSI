using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;

using HorizontalAlignment=System.Windows.HorizontalAlignment;
using MessageBox = System.Windows.MessageBox;
using UserControl = System.Windows.Controls.UserControl;
using Brushes = System.Windows.Media.Brushes;
using ComboBox = System.Windows.Controls.ComboBox;
using CheckBox = System.Windows.Controls.CheckBox;
using TextBox = System.Windows.Controls.TextBox;
using Button = System.Windows.Controls.Button;
using Orientation = System.Windows.Controls.Orientation;
using OpenFileDialog = System.Windows.Forms.OpenFileDialog;
using Cursors = System.Windows.Input.Cursors;
using Panel = System.Windows.Controls.Panel;

namespace French
{
    public partial class MainWindow : Window
    {
        // 🔒 Cached UserControls to retain data on tab switching
        private CCF cachedCCF;
        private Information cachedGeneralInfo;
        private Parameter cachedParameter;
        public DOSSI cachedDossi;
        private PVRT cachedPvrt;
        private TC cachedTC;
        private string lastGeneratedOnTimestamp = null;

        
        public MainWindow()
        {
            InitializeComponent();
            DeleteProjectDetailsFile();
            DeleteSelectedCheckboxFile();
            DeleteCategoryFile();
            DeleteCheckedFile();
            DeleteSettingsFile();
        }
        private void LoadPVRTContent()
        {
            // Check if project details exist
            if (IsProjectDetailsFileEmpty())
            {
                MessageBox.Show("Veuillez d'abord sélectionner le projet dans les informations générales avant d'accéder à PVRT.",
                              "Détails du projet requis",
                              MessageBoxButton.OK,
                              MessageBoxImage.Warning);

                btnPVRT.Style = (Style)FindResource("SidebarButtonStyle");
                return;
            }

            // ✅ Cache PVRT
            if (cachedPvrt == null)
            {
                cachedPvrt = new PVRT
                {
                    HorizontalAlignment = System.Windows.HorizontalAlignment.Stretch,
                    VerticalAlignment = VerticalAlignment.Stretch
                };
            }

            // Connect TC control to PVRT for real-time updates
            if (cachedTC != null)
            {
                cachedPvrt.SetTCControl(cachedTC);
                Debug.WriteLine("Connected TC to PVRT for real-time updates");
            }
            else
            {
                Debug.WriteLine("TC control not available for PVRT connection");
            }

            MainContentFrame.Content = cachedPvrt;
            btnPVRT.Style = (Style)FindResource("ActiveSidebarButtonStyle");
            btnBack.Visibility = Visibility.Visible;
        }
        private void LoadTCContent()
        {
            // Check if project details exist
            if (IsProjectDetailsFileEmpty())
            {
                MessageBox.Show("Veuillez d'abord sélectionner le projet dans les informations générales avant d'accéder à TC.",
                              "Détails du projet requis",
                              MessageBoxButton.OK,
                              MessageBoxImage.Warning);

                btnTC.Style = (Style)FindResource("SidebarButtonStyle");
                return;
            }

            // ✅ Cache TC
            if (cachedTC == null)
            {
                cachedTC = new TC
                {
                    HorizontalAlignment = HorizontalAlignment.Stretch,
                    VerticalAlignment = VerticalAlignment.Stretch
                };
            }

            // If PVRT is already cached, connect it for real-time updates
            if (cachedPvrt != null)
            {
                cachedPvrt.SetTCControl(cachedTC);
                Debug.WriteLine("Connected TC to existing PVRT for real-time updates");
            }

            MainContentFrame.Content = cachedTC;
            btnTC.Style = (Style)FindResource("ActiveSidebarButtonStyle");
            btnBack.Visibility = Visibility.Visible;
        }

        public void SetProjectName(string projectName)
        {
            ProjectName.Text = projectName;
        }

        private void DeleteProjectDetailsFile()
        {
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string detailsDirectory = Path.Combine(projectDirectory, "ProjectDetails");

                if (Directory.Exists(detailsDirectory))
                {
                    var projectFiles = Directory.GetFiles(detailsDirectory, "*_details.txt");

                    foreach (var filePath in projectFiles)
                    {
                        try
                        {
                            File.Delete(filePath);
                            Debug.WriteLine($"Deleted file: {filePath}");
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine($"Error deleting file {filePath}: {ex.Message}");
                        }
                    }

                    if (Directory.GetFiles(detailsDirectory).Length == 0 &&
                        Directory.GetDirectories(detailsDirectory).Length == 0)
                    {
                        Directory.Delete(detailsDirectory);
                        Debug.WriteLine($"Deleted empty directory: {detailsDirectory}");
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error in DeleteProjectDetailsFile: {ex.Message}");
            }
        }
        private void DeleteSelectedCheckboxFile()
        {
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string checkboxFilePath = Path.Combine(projectDirectory, "SelectedCheckbox.txt");

                if (File.Exists(checkboxFilePath))
                {
                    File.Delete(checkboxFilePath);
                    Debug.WriteLine($"Deleted file: {checkboxFilePath}");
                }
                else
                {
                    Debug.WriteLine("SelectedCheckbox.txt file not found.");
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error deleting SelectedCheckbox.txt: {ex.Message}");
            }
        }
        private void DeleteCategoryFile()
        {
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string checkboxFilePath = Path.Combine(projectDirectory, "CATEGORY.txt");

                if (File.Exists(checkboxFilePath))
                {
                    File.Delete(checkboxFilePath);
                    Debug.WriteLine($"Deleted file: {checkboxFilePath}");
                }
                else
                {
                    Debug.WriteLine("SelectedCheckbox.txt file not found.");
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error deleting SelectedCheckbox.txt: {ex.Message}");
            }
        }
        private void DeleteSettingsFile()
        {
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string checkboxFilePath = Path.Combine(projectDirectory, "Settings.txt");

                if (File.Exists(checkboxFilePath))
                {
                    File.Delete(checkboxFilePath);
                    Debug.WriteLine($"Deleted file: {checkboxFilePath}");
                }
                else
                {
                    Debug.WriteLine("SelectedCheckbox.txt file not found.");
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error deleting SelectedCheckbox.txt: {ex.Message}");
            }
        }
        private void DeleteCheckedFile()
        {
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string checkboxFilePath = Path.Combine(projectDirectory, "CHECKED.txt");

                if (File.Exists(checkboxFilePath))
                {
                    File.Delete(checkboxFilePath);
                    Debug.WriteLine($"Deleted file: {checkboxFilePath}");
                }
                else
                {
                    Debug.WriteLine("SelectedCheckbox.txt file not found.");
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error deleting SelectedCheckbox.txt: {ex.Message}");
            }
        }
        private void OnNavigationClick(object sender, RoutedEventArgs e)
        {
            // Reset styles
            ResetButtonStyles();

            var clickedButton = (Button)sender;

            // Handle button click
            if (clickedButton == btnParametres)
            {
                // ✅ Cache Parameter
                if (cachedParameter == null)
                {
                    cachedParameter = new Parameter
                    {
                        HorizontalAlignment = HorizontalAlignment.Stretch,
                        VerticalAlignment = VerticalAlignment.Stretch
                    };
                }
                MainContentFrame.Content = cachedParameter;
            }
            else if (clickedButton == btnPVRT)
            {
                LoadPVRTContent();
            }
            else if (clickedButton == btnDOSSI)
            {
                // ✅ Cache DOSSI
                if (cachedDossi == null)
                {
                    cachedDossi = new DOSSI
                    {
                        HorizontalAlignment = HorizontalAlignment.Stretch,
                        VerticalAlignment = VerticalAlignment.Stretch
                    };
                }
                MainContentFrame.Content = cachedDossi;
            }
            else if (clickedButton == btnTC)
            {
                LoadTCContent();
            }
            else
            {
                // Handle other buttons
                clickedButton.Style = (Style)FindResource("ActiveSidebarButtonStyle");
                btnBack.Visibility = Visibility.Visible;

                string currentGeneratedOn = ReadGeneratedOnTimestamp();

                if (cachedCCF == null || currentGeneratedOn != lastGeneratedOnTimestamp)
                {
                    cachedCCF = new CCF
                    {
                        HorizontalAlignment = HorizontalAlignment.Stretch,
                        VerticalAlignment = VerticalAlignment.Stretch
                    };
                    lastGeneratedOnTimestamp = currentGeneratedOn;
                }
                MainContentFrame.Content = cachedCCF;
            }
        }

        private void ResetButtonStyles()
        {
            btnGeneralInfo.Style = (Style)FindResource("SidebarButtonStyle");
            btnBack.Visibility = Visibility.Collapsed;
            btnCCF.Style = (Style)FindResource("SidebarButtonStyle");
            btnTC.Style = (Style)FindResource("SidebarButtonStyle");
            btnCCTP.Style = (Style)FindResource("SidebarButtonStyle");
            btnPVRT.Style = (Style)FindResource("SidebarButtonStyle");
            btnRapport.Style = (Style)FindResource("SidebarButtonStyle");
            btnParametres.Style = (Style)FindResource("SidebarButtonStyle");
            btnDOSSI.Style = (Style)FindResource("SidebarButtonStyle");
        }

        private bool IsProjectDetailsFileEmpty()
        {
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string detailsDirectory = Path.Combine(projectDirectory, "ProjectDetails");

                // Check if ProjectDetails directory exists
                if (!Directory.Exists(detailsDirectory))
                {
                    return true; // Directory doesn't exist, so files are empty
                }

                // Get all detail files
                var projectFiles = Directory.GetFiles(detailsDirectory, "*_details.txt");

                if (projectFiles.Length == 0)
                {
                    return true; // No files found
                }

                // Check the latest file
                var latestFile = projectFiles.OrderByDescending(f => new FileInfo(f).LastWriteTime).First();

                // Read file content
                var content = File.ReadAllText(latestFile).Trim();

                // Check if file is empty or contains only headers/timestamps
                if (string.IsNullOrEmpty(content))
                {
                    return true;
                }

                // Count meaningful lines (excluding empty lines, timestamps, etc.)
                var lines = File.ReadAllLines(latestFile)
                               .Where(line => !string.IsNullOrWhiteSpace(line))
                               .Where(line => !line.StartsWith("Generated on:"))
                               .Where(line => !line.StartsWith("Project Details File"))
                               .ToList();

                return lines.Count == 0; // If no meaningful lines, consider it empty
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error checking project details file: {ex.Message}");
                return true; // In case of error, consider it empty to be safe
            }
        }
        public void OpenInformationTab()
        {
            // Reset all button styles
            btnCCF.Style = (Style)FindResource("SidebarButtonStyle");
            btnTC.Style = (Style)FindResource("SidebarButtonStyle");
            btnCCTP.Style = (Style)FindResource("SidebarButtonStyle");
            btnPVRT.Style = (Style)FindResource("SidebarButtonStyle");
            btnRapport.Style = (Style)FindResource("SidebarButtonStyle");
            btnParametres.Style = (Style)FindResource("SidebarButtonStyle");
            btnDOSSI.Style = (Style)FindResource("SidebarButtonStyle");

            // Active style for General Info
            btnGeneralInfo.Style = (Style)FindResource("ActiveSidebarButtonStyle");

            // Always use cached general info
            if (cachedGeneralInfo == null)
            {
                cachedGeneralInfo = new Information
                {
                    HorizontalAlignment = HorizontalAlignment.Stretch,
                    VerticalAlignment = VerticalAlignment.Stretch
                };
            }

            // Load General Info in frame
            MainContentFrame.Content = cachedGeneralInfo;
        }

        private string ReadGeneratedOnTimestamp()
        {
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string detailsDirectory = Path.Combine(projectDirectory, "ProjectDetails");

                // Get the latest file
                var projectFiles = Directory.GetFiles(detailsDirectory, "*_details.txt")
                                            .OrderByDescending(f => new FileInfo(f).LastWriteTime)
                                            .ToList();

                if (projectFiles.Any())
                {
                    string lastFile = projectFiles.First();

                    var lines = File.ReadAllLines(lastFile);
                    foreach (var line in lines)
                    {
                        if (line.StartsWith("Generated on:"))
                        {
                            return line.Trim(); // e.g., "Generated on: 2025-08-04 17:17:21"
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error reading timestamp: {ex.Message}");
            }

            return null;
        }

        private void General_Click(object sender, RoutedEventArgs e)
        {
            btnCCF.Style = (Style)FindResource("SidebarButtonStyle");
            btnTC.Style = (Style)FindResource("SidebarButtonStyle");
            btnCCTP.Style = (Style)FindResource("SidebarButtonStyle");
            btnPVRT.Style = (Style)FindResource("SidebarButtonStyle");
            btnRapport.Style = (Style)FindResource("SidebarButtonStyle");
            btnParametres.Style = (Style)FindResource("SidebarButtonStyle");
            btnDOSSI.Style = (Style)FindResource("SidebarButtonStyle");
            btnBack.Visibility = Visibility.Collapsed;
            btnGeneralInfo.Style = (Style)FindResource("ActiveSidebarButtonStyle");

            // ✅ Reuse cached control instead of creating new one
            if (cachedGeneralInfo == null)
            {
                cachedGeneralInfo = new Information();
                cachedGeneralInfo.HorizontalAlignment = HorizontalAlignment.Stretch;
                cachedGeneralInfo.VerticalAlignment = VerticalAlignment.Stretch;
            }

            MainContentFrame.Content = cachedGeneralInfo;
        }
        
        private void Back_Click(object sender, RoutedEventArgs e)
        {
            btnBack.Visibility = Visibility.Collapsed; // Hide back button when going back
            btnGeneralInfo.Style = (Style)FindResource("SidebarButtonStyle");
            // Reset button styles
            btnCCF.Style = (Style)FindResource("SidebarButtonStyle");
            btnTC.Style = (Style)FindResource("SidebarButtonStyle");
            btnCCTP.Style = (Style)FindResource("SidebarButtonStyle");
            btnPVRT.Style = (Style)FindResource("SidebarButtonStyle");
            btnRapport.Style = (Style)FindResource("SidebarButtonStyle");
            btnParametres.Style = (Style)FindResource("ActiveSidebarButtonStyle"); // Keep Parameters active

            // ✅ Use cached Parameter control instead of creating new one
            if (cachedParameter == null)
            {
                cachedParameter = new Parameter();
                cachedParameter.HorizontalAlignment = HorizontalAlignment.Stretch;
                cachedParameter.VerticalAlignment = VerticalAlignment.Stretch;
            }
            MainContentFrame.Content = cachedParameter;
        }
        public void ResetPVRTFTSEntries()
        {
            // Reset FTS entries on the cached PVRT instance
            if (cachedPvrt != null)
            {
                cachedPvrt.ResetFTSEntries();
                Debug.WriteLine("FTS entries reset on cached PVRT instance");
            }
            else
            {
                Debug.WriteLine("Cached PVRT instance is null - cannot reset FTS entries");
            }
        }
    }
}