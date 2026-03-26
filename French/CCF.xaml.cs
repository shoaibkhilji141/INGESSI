using System.Windows;
using System.Windows.Controls;

using System.Diagnostics; // For debugging
using System.IO;          // Add this for File operations
using System;
using System.Windows.Input;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using System.Globalization;
using System.Windows.Media;
using Word = Microsoft.Office.Interop.Word;
using System.Runtime.InteropServices;
// Disambiguate WPF vs WinForms when UseWindowsForms is enabled
using MessageBox = System.Windows.MessageBox;
using TextBox = System.Windows.Controls.TextBox;
using RadioButton = System.Windows.Controls.RadioButton;
using Cursors = System.Windows.Input.Cursors;
using UserControl = System.Windows.Controls.UserControl;
// Add this for Mouse class// Add this for DateTime

namespace French
{
    public partial class CCF : UserControl
    {
        
        private string currentIndex = "Indice A";
        private bool _isLoading = false;
        private string _lastGeneratedDocumentPath = string.Empty;
        private bool _projectValid = false;

        private string originalText;
        private string originalText1;
        private string originalText3;
        private string originalText4;
        private string originalText2;
        private bool isText1Stored = false;
        private bool isText3Stored = false;
        private bool _isInitialized = false;

        private void InitializeTextboxes()
        {
            // Store original text values only once
            originalText2 = TextBox2.Text;
            originalText4 = TextBox4.Text;
            originalText = TextBox5.Text;
            originalText1 = TextBox1.Text;
            originalText3 = TextBox3.Text;

            isText1Stored = true;
            isText3Stored = true;

            Debug.WriteLine("CCF textboxes initialized once");
        }

        public CCF()
        {
            _projectValid = CheckProjectValidity();

            if (!_projectValid)
            {
                // Don't proceed with initialization
                return;
            }

            InitializeComponent();
            this.Loaded += CCF_Loaded;

            // Initialize the current index tracking BEFORE setting up event handlers
            currentIndex = "Indice A";

            LoadProjectName();
            SetCurrentDate();
            LoadComboBoxIndices();

            // Set default selections WITHOUT triggering events
            _isLoading = true;
            _publisherComboBox.SelectedIndex = 0;
            _indexComboBox.SelectedIndex = 0;
            _isLoading = false;
            
            // Initialize zone type visibility
            if (SSI_A.IsChecked == false && SSI_B.IsChecked == false &&
                SSI_C.IsChecked == false && SSI_D.IsChecked == false && SSI_E.IsChecked == false)
            {
                ZoneType_2.Visibility = Visibility.Collapsed;
                ZoneType_1.Visibility = Visibility.Collapsed;
                ZoneType_3.Visibility = Visibility.Collapsed;
                ZoneType_4.Visibility = Visibility.Collapsed;
                ZoneType_5.Visibility = Visibility.Collapsed;
            }


            // FIRST: Set up all event handlers
            SetupEventHandlers();

            // THEN: Load initial data (this will now trigger auto-save properly)
            LoadFormData(currentIndex);
            // Initialize checkbox texts
            InitializeCheckboxTexts();
            // Set up initial visibility states
            UpdateCompartmentCheckboxesVisibility();
            UpdateDesenfumageCheckboxesVisibility();
            this.Loaded += (s, e) =>
            {
                SSI_A.IsChecked = true;
                CollectFormData();
            };
           
        }
        private void CCF_Loaded(object sender, RoutedEventArgs e)
        {
            if (!_isInitialized)
            {
                InitializeTextboxes();
                _isInitialized = true;
            }
        }

        private void InitializeCheckboxTexts()
        {
            // Set default texts for checkbox textboxes
            TextBox_6_2_1_18.Text = "6.2.1.18 Scénarios";
            TextBox_6_2_1_19.Text = "6.2.1.19 Portes à fermeture automatique";
            TextBox_6_2_1_20.Text = "6.2.1.20 Clapets coupe-feu";
            TextBox_6_2_1_21.Text = "6.2.1.21 Réarmement du DAS";
            TextBox_6_2_1_22.Text = "6.2.1.22 Non-arrêt des cabines d'ascenseur";
            TextBox_6_2_1_23.Text = "6.2.1.23 Arrêt technique lié à la fonction de compartimentage";
            TextBox_6_2_1_25.Text = "6.2.1.25 Volets et ouvrants de désenfumage";
            TextBox_6_2_1_26.Text = "6.2.1.26 Dispositif d'évacuation naturelle de fumées de chaleur (DENFC)";
            TextBox_6_2_1_29.Text = "6.2.1.29 Ventilateurs et coffrets de relayage";
            TextBox_6_2_1_30.Text = "6.2.1.30 Arrêt des ventilateurs (arrêt pompier)";

            // Set default style for all checkbox textboxes
            SetTextBoxDefaultStyle(TextBox_6_2_1_18);
            SetTextBoxDefaultStyle(TextBox_6_2_1_19);
            SetTextBoxDefaultStyle(TextBox_6_2_1_20);
            SetTextBoxDefaultStyle(TextBox_6_2_1_21);
            SetTextBoxDefaultStyle(TextBox_6_2_1_22);
            SetTextBoxDefaultStyle(TextBox_6_2_1_23);
            SetTextBoxDefaultStyle(TextBox_6_2_1_25);
            SetTextBoxDefaultStyle(TextBox_6_2_1_26);
            SetTextBoxDefaultStyle(TextBox_6_2_1_29);
            SetTextBoxDefaultStyle(TextBox_6_2_1_30);
        }
        private void CheckboxTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (_isLoading || !_isDataLoaded) return;

            var textBox = sender as TextBox;
            if (textBox != null)
            {
                // Update style based on whether text matches default
                string defaultText = GetDefaultTextForCheckboxTextBox(textBox.Name);
                if (textBox.Text == defaultText)
                {
                    SetTextBoxDefaultStyle(textBox);
                }
                else
                {
                    SetTextBoxEditedStyle(textBox);
                }

                AutoSaveFormData();
            }
        }

        private string GetDefaultTextForCheckboxTextBox(string textBoxName)
        {
            switch (textBoxName)
            {
                case "TextBox_6_2_1_18": return "6.2.1.18 Scénarios";
                case "TextBox_6_2_1_19": return "6.2.1.19 Portes à fermeture automatique";
                case "TextBox_6_2_1_20": return "6.2.1.20 Clapets coupe-feu";
                case "TextBox_6_2_1_21": return "6.2.1.21 Réarmement du DAS";
                case "TextBox_6_2_1_22": return "6.2.1.22 Non-arrêt des cabines d'ascenseur";
                case "TextBox_6_2_1_23": return "6.2.1.23 Arrêt technique lié à la fonction de compartimentage";
                case "TextBox_6_2_1_25": return "6.2.1.25 Volets et ouvrants de désenfumage";
                case "TextBox_6_2_1_26": return "6.2.1.26 Dispositif d'évacuation naturelle de fumées de chaleur (DENFC)";
                case "TextBox_6_2_1_29": return "6.2.1.29 Ventilateurs et coffrets de relayage";
                case "TextBox_6_2_1_30": return "6.2.1.30 Arrêt des ventilateurs (arrêt pompier)";
                default: return string.Empty;
            }
        }
        private void SetupEventHandlers()
        {
            // Text change events
            TextBox5.TextChanged += (s, e) => AutoSaveFormData();
            TextBox3.TextChanged += (s, e) => AutoSaveFormData();
            TextBox4.TextChanged += (s, e) => AutoSaveFormData();
            TextBox2.TextChanged += (s, e) => AutoSaveFormData();
            TextBox1.TextChanged += (s, e) => AutoSaveFormData();
            newTextBox.TextChanged += (s, e) => AutoSaveFormData();
            SansObjetTextBox.TextChanged += (s, e) => AutoSaveFormData();
            DateTextBox.TextChanged += (s, e) => AutoSaveFormData();

            // TextBoxes associated with checkboxes
            TextBox_6_2_1_18.TextChanged += (s, e) => AutoSaveFormData();
            TextBox_6_2_1_19.TextChanged += (s, e) => AutoSaveFormData();
            TextBox_6_2_1_20.TextChanged += (s, e) => AutoSaveFormData();
            TextBox_6_2_1_21.TextChanged += (s, e) => AutoSaveFormData();
            TextBox_6_2_1_22.TextChanged += (s, e) => AutoSaveFormData();
            TextBox_6_2_1_23.TextChanged += (s, e) => AutoSaveFormData();
            TextBox_6_2_1_25.TextChanged += (s, e) => AutoSaveFormData();
            TextBox_6_2_1_26.TextChanged += (s, e) => AutoSaveFormData();
            TextBox_6_2_1_29.TextChanged += (s, e) => AutoSaveFormData();
            TextBox_6_2_1_30.TextChanged += (s, e) => AutoSaveFormData();

            // Numeric text boxes
            NumericTextBox1.TextChanged += (s, e) => AutoSaveFormData();
            NumericTextBox2.TextChanged += (s, e) => AutoSaveFormData();
            NumericTextBox3.TextChanged += (s, e) => AutoSaveFormData();
            NumericTextBox4.TextChanged += (s, e) => AutoSaveFormData();
            NumericTextBox5.TextChanged += (s, e) => AutoSaveFormData();

            // Checkbox events
            SetupCheckboxEvents();
            SetupRadioButtonEvents();

            // ComboBox selection change
            _indexComboBox.SelectionChanged += _indexComboBox_SelectionChanged;
        }

        private void SetupCheckboxEvents()
        {
            // Main checkboxes
            CheckBox_6_1_3.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_1_3.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_1_5.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_1_5.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_3.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_3.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_14.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_14.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_15.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_15.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_16.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_16.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_17.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_17.Unchecked += (s, e) => AutoSaveFormData();

            // Master compartment checkbox with special handling
            MainCompartmentCheckBox.Checked += (s, e) => {
                UpdateCompartmentCheckboxesVisibility();
                AutoSaveFormData();
            };
            MainCompartmentCheckBox.Unchecked += (s, e) => {
                UpdateCompartmentCheckboxesVisibility();
                AutoSaveFormData();
            };

            // Sub-compartment checkboxes
            CheckBox_6_2_1_18.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_18.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_19.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_19.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_20.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_20.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_21.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_21.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_22.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_22.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_23.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_23.Unchecked += (s, e) => AutoSaveFormData();

            // Master desenfumage checkbox with special handling
            MainDesenfumageCheckBox.Checked += (s, e) => {
                UpdateDesenfumageCheckboxesVisibility();
                AutoSaveFormData();
            };
            MainDesenfumageCheckBox.Unchecked += (s, e) => {
                UpdateDesenfumageCheckboxesVisibility();
                AutoSaveFormData();
            };

            // Sub-desenfumage checkboxes
            CheckBox_6_2_1_25.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_25.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_26.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_26.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_29.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_29.Unchecked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_30.Checked += (s, e) => AutoSaveFormData();
            CheckBox_6_2_1_30.Unchecked += (s, e) => AutoSaveFormData();

            // Other checkboxes
            SansObjetCheckBox.Checked += (s, e) => AutoSaveFormData();
            SansObjetCheckBox.Unchecked += (s, e) => AutoSaveFormData();
            LocauxSommeilCheckBox.Checked += (s, e) => AutoSaveFormData();
            LocauxSommeilCheckBox.Unchecked += (s, e) => AutoSaveFormData();
        }

        private void SetupRadioButtonEvents()
        {
           

            // SSI category radio buttons
            SSI_A.Checked += (s, e) => AutoSaveFormData();
            SSI_B.Checked += (s, e) => AutoSaveFormData();
            SSI_C.Checked += (s, e) => AutoSaveFormData();
            SSI_D.Checked += (s, e) => AutoSaveFormData();
            SSI_E.Checked += (s, e) => AutoSaveFormData();

            // Zone type radio buttons
            ZoneType_1.Checked += (s, e) => AutoSaveFormData();
            ZoneType_2.Checked += (s, e) => AutoSaveFormData();
            ZoneType_5.Checked += (s, e) => AutoSaveFormData();
            ZoneType_3.Checked += (s, e) => AutoSaveFormData();
            ZoneType_4.Checked += (s, e) => AutoSaveFormData();
        }

        // New method that checks the loading flag
        private void AutoSaveFormData()
        {
            if (!_isLoading)
            {
                SaveCurrentFormData(currentIndex);
            }
        }


        private string storagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "indices.txt");

        private void LoadComboBoxIndices()
        {
            _indexComboBox.Items.Clear();

            try
            {
                if (File.Exists(storagePath))
                {
                    var lines = File.ReadAllLines(storagePath)
                                  .Where(line => !string.IsNullOrWhiteSpace(line))
                                  .Select(line => line.Trim())
                                  .Distinct()
                                  .OrderBy(line => line);

                    foreach (string line in lines)
                    {
                        _indexComboBox.Items.Add(new ComboBoxItem { Content = line });
                    }
                }

                // If no items loaded, add defaults
                if (_indexComboBox.Items.Count == 0)
                {
                    string[] defaultIndices = { "Indice A", "Indice B", "Indice C", "Indice D", "Indice E" };
                    foreach (string index in defaultIndices)
                    {
                        _indexComboBox.Items.Add(new ComboBoxItem { Content = index });
                    }
                    SaveComboBoxIndices();
                }

                // Select first item
                if (_indexComboBox.Items.Count > 0)
                {
                    _indexComboBox.SelectedIndex = 0;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading indices: {ex.Message}");
            }
        }

        private void SaveComboBoxIndices()
        {
            try
            {
                var indices = _indexComboBox.Items.Cast<ComboBoxItem>()
                              .Select(item => item.Content.ToString().Trim())
                              .Distinct()
                              .OrderBy(x => x)
                              .ToArray();

                File.WriteAllLines(storagePath, indices);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saving indices: {ex.Message}");
            }
        }

        private void DateTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            // Optional: ignore placeholder text
            if (DateTextBox.Text == "dd/mm/yyyy" || string.IsNullOrWhiteSpace(DateTextBox.Text))
                return;

            // Save to file automatically
            SaveFormDataToFile();
        }

        private void _indexComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_indexComboBox.SelectedItem is ComboBoxItem selectedItem)
            {
                string newIndex = selectedItem.Content.ToString().Trim();
                SaveFormDataToFile();
                // Don't do anything if we're selecting the same index
                if (newIndex == currentIndex)
                    return;

                // Save current data before switching (but only if not loading)
                if (!_isLoading)
                {
                    SaveCurrentFormData(currentIndex);
                }

                // Set loading flag to prevent auto-save during data loading
                _isLoading = true;

                // Load data for new index
                LoadFormData(newIndex);

                // Update current index
                currentIndex = newIndex;

                // Re-enable auto-save
                _isLoading = false;

                // Auto-add next index logic
                AutoAddNextIndex(newIndex);
            }
        }

        private void AutoAddNextIndex(string selectedIndex)
        {
            if (selectedIndex.StartsWith("Indice "))
            {
                // Get the highest existing letter
                char maxChar = _indexComboBox.Items.Cast<ComboBoxItem>()
                                    .Select(item => item.Content.ToString().Trim())
                                    .Where(s => s.StartsWith("Indice "))
                                    .Select(s => s.Last())
                                    .DefaultIfEmpty('A')
                                    .Max();

                // If selected is at or near the max, add the next index
                char selectedChar = selectedIndex.Last();
                if (selectedChar >= maxChar - 1) // near the max
                {
                    char nextChar = (char)(maxChar + 1);
                    if (nextChar <= 'Z')
                    {
                        string nextIndex = $"Indice {nextChar}";
                        if (!_indexComboBox.Items.Cast<ComboBoxItem>()
                                       .Any(item => item.Content.ToString() == nextIndex))
                        {
                            _indexComboBox.Items.Add(new ComboBoxItem { Content = nextIndex });
                            SaveComboBoxIndices(); // Assuming this method exists
                        }
                    }
                }
            }
        }


        private void OpenDocument_Click(object sender, RoutedEventArgs e)
        {
            OpenGeneratedDocument();
        }

        private bool CheckProjectValidity()
        {
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string detailsDirectory = Path.Combine(projectDirectory, "ProjectDetails");

                if (!Directory.Exists(detailsDirectory))
                {
                    ShowErrorMessage("Aucun projet trouvé. Veuillez sélectionner un projet dans l'onglet 'Informations Générales'.");
                    return false;
                }

                var projectFiles = Directory.GetFiles(detailsDirectory, "*_details.txt")
                                          .OrderByDescending(f => new FileInfo(f).LastWriteTime)
                                          .ToList();

                if (!projectFiles.Any())
                {
                    ShowErrorMessage("Aucun projet trouvé. Veuillez sélectionner un projet dans l'onglet 'Informations Générales'.");
                    return false;
                }

                foreach (var filePath in projectFiles)
                {
                    if (new FileInfo(filePath).Length == 0)
                    {
                        continue;
                    }

                    string[] lines = File.ReadAllLines(filePath);
                    string projectNameLine = lines.FirstOrDefault(l => l.StartsWith("Project Name:"));

                    if (projectNameLine != null && !string.IsNullOrWhiteSpace(projectNameLine.Substring("Project Name: ".Length).Trim()))
                    {
                        return true;
                    }
                }

                ShowErrorMessage("Aucun projet valide trouvé. Veuillez sélectionner un projet dans l'onglet 'Informations Générales'.");
                return false;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error checking project validity: {ex.Message}");
                ShowErrorMessage("Erreur lors de la vérification du projet. Veuillez sélectionner un projet dans l'onglet 'Informations Générales'.");
                return false;
            }
        }

        private void ShowErrorMessage(string message)
        {
            MessageBox.Show(message, "Projet manquant", MessageBoxButton.OK, MessageBoxImage.Warning);
        }

        public string SelectedSSICategory
        {
            get
            {
                if (SSI_A?.IsChecked == true) return "A";
                if (SSI_B?.IsChecked == true) return "B";
                if (SSI_C?.IsChecked == true) return "C";
                if (SSI_D?.IsChecked == true) return "D";
                if (SSI_E?.IsChecked == true) return "E";
                return "« sans objet »"; // Return "sans objet" when nothing is selected
            }
        }

        public string SelectedZoneType
        {
            get
            {
                var selectedZones = new List<string>();

                // Check each checkbox with null-conditional operator
                if (ZoneType_1?.IsChecked == true) selectedZones.Add("1");
                if (ZoneType_2?.IsChecked == true) selectedZones.Add("2a");
                if (ZoneType_3?.IsChecked == true) selectedZones.Add("3");
                if (ZoneType_4?.IsChecked == true) selectedZones.Add("4");
                if (ZoneType_5?.IsChecked == true) selectedZones.Add("2b");

                return selectedZones.Count > 0
                    ? string.Join(", ", selectedZones)
                    : "« sans objet »"; // Return "sans objet" when nothing is selected
            }
        }
        private void SSICategory_Checked(object sender, RoutedEventArgs e)
        {
            SaveCheckedSelections();
            // Add null checks for safety
            if (ZoneType_1 == null || ZoneType_2 == null ||
                ZoneType_3 == null || ZoneType_4 == null || ZoneType_5 == null)
                return;
            SaveFormDataToFile(); 
            // Your existing visibility logic...
            ZoneType_1.Visibility = Visibility.Visible;
            ZoneType_2.Visibility = Visibility.Visible;
            ZoneType_3.Visibility = Visibility.Visible;
            ZoneType_4.Visibility = Visibility.Visible;
            ZoneType_5.Visibility = Visibility.Visible;
            if (SSI_A.IsChecked == true)
            {
                ZoneType_2.Visibility = Visibility.Collapsed;
                ZoneType_3.Visibility = Visibility.Collapsed;
                ZoneType_4.Visibility = Visibility.Collapsed;
                ZoneType_5.Visibility = Visibility.Collapsed;
                ZoneType_1.IsChecked = true;
                
            }
            else if (SSI_B.IsChecked == true)
            {
                // Only show "2" for category B (assuming "2a" is your RadioButton 2)
                ZoneType_1.Visibility = Visibility.Collapsed;
                ZoneType_3.Visibility = Visibility.Collapsed;
                ZoneType_4.Visibility = Visibility.Collapsed;
                ZoneType_5.Visibility = Visibility.Collapsed;
                ZoneType_2.IsChecked = true;
            }
            else if (SSI_C.IsChecked == true)
            {
                // Hide "1" and "4" for category C
                ZoneType_1.Visibility = Visibility.Collapsed;
                ZoneType_4.Visibility = Visibility.Collapsed;
                ZoneType_2.IsChecked = true;
                
            }
            else if (SSI_D.IsChecked == true)
            {
                // Hide "1" for category D
                ZoneType_1.Visibility = Visibility.Collapsed;
                ZoneType_2.IsChecked = true;


            }
            else if (SSI_E.IsChecked == true)
            {
                // Hide "1" for category E
                ZoneType_1.Visibility = Visibility.Collapsed;
                ZoneType_2.IsChecked = true;

            }
        }
        private void DateTextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (DateTime.TryParseExact(DateTextBox.Text, "dd/MM/yyyy",
                CultureInfo.InvariantCulture, DateTimeStyles.None, out _))
            {
                // Date is valid
            }
            else
            {
                MessageBox.Show("Please enter a valid date in dd/mm/yyyy format");
                DateTextBox.Text = DateTime.Now.ToString("dd/MM/yyyy");
            }
        }
        private void SetCurrentDate()
        {
            // Set to current date in dd/MM/yyyy format
            DateTextBox.Text = DateTime.Now.ToString("dd/MM/yyyy");
        }
        private void LoadProjectName()
        {
            try
            {
                // Get the project's executable directory
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string detailsDirectory = Path.Combine(projectDirectory, "ProjectDetails");

                if (!Directory.Exists(detailsDirectory))
                {
                    Debug.WriteLine("ProjectDetails directory not found");
                    SetDefaultText();
                    return;
                }

                // Get all project details files sorted by last write time (newest first)
                var projectFiles = Directory.GetFiles(detailsDirectory, "*_details.txt")
                                          .OrderByDescending(f => new FileInfo(f).LastWriteTime)
                                          .ToList();

                if (projectFiles.Any())
                {
                    foreach (var filePath in projectFiles)
                    {
                        try
                        {
                            string[] lines = File.ReadAllLines(filePath);

                            // Extract all relevant information
                            string projectName = GetValueFromLine(lines, "Project Name:");
                            string projectType = GetValueFromLine(lines, "ProjectType:");
                            string projectCategory = GetValueFromLine(lines, "ProjectCategory:");

                            if (!string.IsNullOrEmpty(projectName))
                            {
                                // Update UI elements
                                ProjectNameLabel.Content = projectName;

                                // Update Type TextBlocks
                                if (!string.IsNullOrEmpty(projectType))
                                {
                                    // Replace "J," with the project type
                                    TypeTextBlock1.Text = projectType;
                                    
                                }

                                // Update Category TextBlock
                                if (!string.IsNullOrEmpty(projectCategory))
                                {
                                    CategoryTextBlock.Text = projectCategory;
                                }

                                Debug.WriteLine($"Loaded project details from {filePath}");
                                return;
                            }
                        }
                        catch (IOException ioEx)
                        {
                            Debug.WriteLine($"Skipping corrupted file {filePath}: {ioEx.Message}");
                            continue;
                        }
                    }
                }

                Debug.WriteLine("No valid project details found in files");
                SetDefaultText();
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error loading project details: {ex.Message}");
                SetDefaultText();
            }
        }

        private string GetValueFromLine(string[] lines, string prefix)
        {
            string line = lines.FirstOrDefault(l => l.StartsWith(prefix));
            return line != null ? line.Substring(prefix.Length).Trim() : string.Empty;
        }

        private void SetDefaultText()
        {
            ProjectNameLabel.Content = "Nom du Chantier";
            TypeTextBlock1.Text = "J";
            TypeTextBlock2.Text = " avec locaux à sommeil";
            CategoryTextBlock.Text = "4ème";
        }
        private void TextBox_GotFocus(object sender, RoutedEventArgs e)
        {
            if (sender is TextBox textBox)
            {
                Debug.WriteLine($"TextBox focused: {textBox.Name}");
                Debug.WriteLine($"Current text: '{textBox.Text}'");

                // Check if the current text is the default text
                if (IsDefaultText(textBox, textBox.Text))
                {
                    Debug.WriteLine($"Clearing default text for {textBox.Name}");
                    textBox.Text = "";
                    SetTextBoxEditedStyle(textBox);
                }
                else
                {
                    // Text has already been edited, just ensure correct style
                    SetTextBoxEditedStyle(textBox);
                }
            }
        }


        public string SelectedPublisher { get; set; } = "Fabrice Benitez"; // Default value
        public string SelectedIndex { get; set; }// Default value
        
        private void _publisherComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_publisherComboBox.SelectedItem is ComboBoxItem selectedItem)
            {
                SelectedPublisher = selectedItem.Content.ToString();
            }
        }
        private void ReplaceHeaderAndFooter(WordprocessingDocument doc)
        {
            try
            {
                // --- Replace in ALL headers ---
                foreach (var headerPart in doc.MainDocumentPart.HeaderParts)
                {
                    var header = headerPart.Header;
                    bool changed = false;
                    foreach (var text in header.Descendants<Text>())
                    {
                        if (text.Text.Contains("Indice A"))
                        {
                            text.Text = text.Text.Replace("Indice A", SelectedIndex);
                            changed = true;
                        }
                        if (text.Text.Contains("F. BENITEZ"))
                        {
                            text.Text = text.Text.Replace("F. BENITEZ", SelectedPublisher);
                            changed = true;
                        }
                    }
                    if (changed) header.Save();
                }

                // --- Replace in ALL footers ---
                foreach (var footerPart in doc.MainDocumentPart.FooterParts)
                {
                    var footer = footerPart.Footer;
                    bool changed = false;
                    foreach (var text in footer.Descendants<Text>())
                    {
                        if (text.Text.Contains("F. BENITEZ"))
                        {
                            text.Text = text.Text.Replace("F. BENITEZ", SelectedPublisher);
                            changed = true;
                        }

                    }
                    if (changed) footer.Save();
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing header/footer: {ex.Message}");
            }
        }
        private void ReplaceSSICategoryAndZoneType(Body body)
        {
            try
            {
                string[] searchPhrases = {
            "HelloEveryOneHowAreYou",
            "HelloEveryOneHowAreYou",
            "HelloEveryOneHowAreYou",
            "HelloEveryOneHowAreYou"
        };

                // Determine the replacement text based on whether values are empty
                string replacement;
                if (string.IsNullOrEmpty(SelectedSSICategory) && string.IsNullOrEmpty(SelectedZoneType))
                {
                    replacement = "SSI de catégorie « sans objet » avec équipement d'alarme de type « sans objet »";
                }
                else if (string.IsNullOrEmpty(SelectedSSICategory))
                {
                    replacement = $"SSI de catégorie « sans objet » avec équipement d'alarme de type {SelectedZoneType}";
                }
                else if (string.IsNullOrEmpty(SelectedZoneType))
                {
                    replacement = $"SSI de catégorie {SelectedSSICategory} avec équipement d'alarme de type « sans objet »";
                }
                else
                {
                    replacement = $"SSI de catégorie {SelectedSSICategory} avec équipement d'alarme de type {SelectedZoneType}";
                }

                // Get all paragraphs in the document
                var paragraphs = body.Descendants<Paragraph>().ToList();

                foreach (var paragraph in paragraphs)
                {
                    // Get the full text of the paragraph
                    string paragraphText = GetParagraphText(paragraph);

                    // Check if this paragraph contains our target text
                    if (searchPhrases.Any(phrase => paragraphText.Contains(phrase)))
                    {
                        // Get all runs in this paragraph
                        var runs = paragraph.Elements<Run>().ToList();

                        // Rebuild the paragraph with our replacement
                        paragraph.RemoveAllChildren<Run>();

                        // Create a new run with the replaced text
                        var newRun = new Run();
                        var newText = new Text(searchPhrases.Aggregate(paragraphText,
                            (current, phrase) => current.Replace(phrase, replacement)));

                        // Preserve formatting by copying properties from first existing run
                        if (runs.Count > 0 && runs[0].RunProperties != null)
                        {
                            newRun.RunProperties = (RunProperties)runs[0].RunProperties.CloneNode(true);
                        }

                        newRun.AppendChild(newText);
                        paragraph.AppendChild(newRun);

                        return; // Exit after first replacement
                    }
                }

                MessageBox.Show("SSI category phrase not found in document paragraphs.", "Warning");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error replacing SSI category: {ex.Message}", "Error");
            }
        }
        private void HandleExternalActionIndicatorSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("HellogKeseho")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text '6.1.3 HellogKeseho' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_1_3.IsChecked == true)
                {
                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                CreateSectionHeader("6.1.3\t\t\t\tIndicateur d'Action Externe (IA)"),
                CreateNormalParagraph("\tL'indication d'action se présente sous la forme d'une boitier plastique intégrant un voyant lumineux de type LED, de couleur rouge."),
                CreateNormalParagraph("L'IA assure la répétition d'état d'alarme feu d'un détecteur ou d'un ensemble de détecteurs automatiques d'incendie."),
                CreateNormalParagraph("Ils seront placés au niveau, dans les circulations communes, à minima aux emplacements suivants :"),
                CreateFormattedBullet("Au droit de chaque porte d'entrée, pour les équipements installés dans une chambre ;"),
                CreateFormattedBullet("Au droit de chaque porte d'entrée, pour les équipements installés dans un local."),
                CreateNormalParagraph("Les IA seront raccordés aux détecteurs par du câble de catégorie C2 – 1 paire 8/10ème.")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling external action indicator section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // Helper methods for creating formatted content
        private Paragraph CreateSectionHeader(string text)
        {
            return new Paragraph(
                new ParagraphProperties(
                    new SpacingBetweenLines() { After = "100" }
                ),
                new Run(
                    new RunProperties(
                        new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                        new FontSize() { Val = "20" },
                        new Bold(),
                        new Italic() // 👈 Added italic style
                    ),
                    new Text(text)
                )
            );
        }


        private Paragraph CreateNormalParagraph(string text)
        {
            return new Paragraph(
                new ParagraphProperties(
                    new SpacingBetweenLines() { After = "80" },
                    new Justification() { Val = JustificationValues.Both }
                ),
                new Run(
                    new RunProperties(
                        new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                        new FontSize() { Val = "20" }
                    ),
                    new Text(text) { Space = SpaceProcessingModeValues.Preserve } // 👈 preserve spaces and tabs
                )
            );
        }


        private void Create_Click(object sender, RoutedEventArgs e)
        {
            if (!ValidateFields(out List<string> missingFields))
            {
                bool userWantsToProceed = ShowValidationDialog(missingFields);
                if (!userWantsToProceed)
                    return; // Stop only if user clicked "No"
            }

            try
            {
                Mouse.OverrideCursor = Cursors.Wait;

                string appDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string templatePath = Path.Combine(appDirectory, "Document", "CCF Explicatif.docx");

                // Parse project details first to get required information
                var details = ParseProjectDetails();

                if (!details.TryGetValue("Project Name", out string projectName))
                {
                    MessageBox.Show("Project Name not found in details file.", "Error",
                                 MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                if (!details.TryGetValue("ProjectCity", out string city))
                {
                    MessageBox.Show("Project City not found in details file.", "Error",
                                 MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                if (!details.TryGetValue("FileNumber", out string filenumber))
                {
                    MessageBox.Show("File number not found in details file.", "Error",
                                 MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                if (!details.TryGetValue("Work", out string work))
                {
                    MessageBox.Show("Work not found in details file.", "Error",
                                 MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                // Get the selected index from combobox
                string indexValue = "A"; // Default to "A" since "Indice A" is selected by default

                if (_indexComboBox.SelectedItem is ComboBoxItem selectedItem)
                {
                    // Extract just the letter from "Indice A", "Indice B", etc.
                    string content = selectedItem.Content?.ToString() ?? "Indice A";
                    if (content.Contains("Indice"))
                    {
                        // Extract the letter part (A, B, C, etc.)
                        indexValue = content.Replace("Indice", "").Trim();
                    }
                    else
                    {
                        indexValue = content;
                    }
                }
                else if (_indexComboBox.SelectedItem != null)
                {
                    indexValue = _indexComboBox.SelectedItem.ToString();
                }
                // Use project path from database (Affairs folder)
                string affairsPathClick = ProjectPathHelper.GetProjectAffairsPath();
                if (string.IsNullOrWhiteSpace(affairsPathClick))
                {
                    MessageBox.Show("Aucun chemin de projet (Affaires) enregistré. Créez d'abord le dossier projet via Paramètres > Répertoire (Modèle).",
                        "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
                string targetDirectory = ProjectPathHelper.GetCCFDocumentsFolder(affairsPathClick);
                if (string.IsNullOrWhiteSpace(targetDirectory))
                {
                    MessageBox.Show("Impossible de déterminer le dossier CCF.", "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                // Ensure the target directory exists
                Directory.CreateDirectory(targetDirectory);

                // Get the next sequential number
                int nextNumber = GetNextSequentialNumber(targetDirectory, projectName, city);
                string numberPrefix = nextNumber.ToString("D2"); // Format as 01, 02, 03, etc.

                // Create the new file name with the required format
                string creationDate = DateTime.Now.ToString("yyyyMMdd");
                string newFileName = $"{numberPrefix}-CCF SSI-{projectName}-{city}-{creationDate}-IND {indexValue}.docx";
                string newFilePath = Path.Combine(targetDirectory, newFileName);
                _lastGeneratedDocumentPath = newFilePath;

                if (!File.Exists(templatePath))
                {
                    MessageBox.Show("Template document not found", "Error",
                                  MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                // Copy the template to the new location
                File.Copy(templatePath, newFilePath);

                // Open the document with proper settings
                using (WordprocessingDocument doc = WordprocessingDocument.Open(newFilePath, true))
                {
                    // Ensure we have access to the main document part
                    if (doc.MainDocumentPart == null)
                    {
                        MessageBox.Show("The document is corrupted - MainDocumentPart is missing", "Error",
                                      MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }

                    // Get the document body with null checks
                    Body body = doc.MainDocumentPart.Document.Body;
                    if (body == null)
                    {
                        MessageBox.Show("The document is corrupted - Body is missing", "Error",
                                      MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }
                    
                    HandleExternalActionIndicatorSection(body);
                    // Replace all sections in sequence
                    HandleDAGSIndicatorSection(body);
                    ReplaceExactMatchesEnhanced(doc);
                    HandleTREIndicatorSection(body);
                    HandleDVAFIndicatorSection(body);
                    HandleEmergencyExitsSection(body);
                    HandleEmergencyLightingSection(body);
                    HandleTechnicalStopSection(body);
                    HandleSmokeControlSection(body);
                    HandleSmokeExhaustSection(body);
                    HandleVentilatorsSection(body);
                    HandleFanStopControlSection(body);
                    HandleScenariosSection(body);
                    // Call this method when you want to process the compartment text
                    ReplaceCompartmentText(doc);
                    ReplaceDessenText(doc);
                    HandleAutoDoorsSection(body);
                    HandleTechnicalShutdownSection(body);
                    HandleDasRearmSection(body);
                    HandleFireDamperSection(body);
                    HandleElevatorNonStopSection(body);
                    ReplaceProjectInformation(body);
                    ReplaceHeaderAndFooter(doc);
                    ReplaceTextInAllHeaders(doc, "Yoohoooo", projectName);
                    // First, read the SelectedCheckbox.txt to determine which sections are available
                    string[] selectedSections = GetSelectedSectionsFromCheckboxFile();

                    // Call replace functions only for available sections
                    foreach (string section in selectedSections)
                    {
                        switch (section.ToUpper())
                        {
                            case "ERP":
                                ReplaceERPSection(body);
                                break;
                            case "ERT":
                                ReplaceERTSection(body);
                                break;
                            case "IGH":
                                ReplaceIGHSection(body);
                                break;
                            case "ICPE":
                                ReplaceICPESection(body);
                                break;
                            case "HABITATION":
                                ReplaceHABITATIONSection(body);
                                break;
                        }
                    }

                    // Replace sections that are NOT available with empty spaces
                    string[] allSections = { "ERP", "ERT", "IGH", "ICPE", "HABITATION" };
                    foreach (string section in allSections)
                    {
                        if (!selectedSections.Contains(section, StringComparer.OrdinalIgnoreCase))
                        {
                            string sectionPlaceholder = $"{section.ToUpper()}SECTION";
                            ReplaceTextInEntireDocument(doc, sectionPlaceholder, " ");
                        }
                    }
                    ReplaceCategorySection(body);
                    ReplaceTextInAllHeaders(doc, "00000000", filenumber);
                    ReplaceTextInAllHeaders(doc, "Work", work);
                    ReplaceTextInAllFooters(doc, "Work", work);
                    ReplaceSSICategoryAndZoneType(body);

                    if (TextBox5.Text == originalText)
                    {
                        ReplaceTextInEntireDocument2(doc, "Singlehimarega", "sans objet");
                    }
                    else
                    {
                        ReplaceTextInEntireDocument2(doc, "Singlehimarega", TextBox5.Text);
                    }
                    if (TextBox4.Text == originalText4) { ReplaceTextInEntireDocument(doc, "Nahimainahimarunga", "sans objet"); }
                    else { ReplaceTextInEntireDocument(doc, "Nahimainahimarunga", TextBox4.Text); }
                    if (TextBox3.Text == originalText3) { ReplaceTextInEntireDocument(doc, "HanTuMarega", "sans objet"); }
                    else { ReplaceTextInEntireDocument(doc, "HanTuMarega", TextBox3.Text); }
                    if (TextBox2.Text == originalText2) { ReplaceTextInEntireDocument(doc, "BilkulMarega", "sans objet"); }
                    else { ReplaceTextInEntireDocument(doc, "BilkulMarega", TextBox2.Text); }
                    // Add this line with the other replacements:
                    if (string.IsNullOrWhiteSpace(newTextBox.Text))
                    {
                        ReplaceTextInEntireDocument(doc, "IsmeNewTextBox", "sans objet");
                    }
                    else
                    {
                        ReplaceTextInEntireDocument(doc, "IsmeNewTextBox", newTextBox.Text);
                    }

                    ReplaceEquipmentList(body);
                    //ReplaceNotApplicable(body);
                    ReplaceZoneDefinitions(body);
                    ReplaceWantWithTypeTextBlocks(body);
                    ReplaceLoveWithCategoryTextBlock(body);
                    ReplaceNow12WithSansObjetContent(body);

                    SaveFormDataToFile();
                    // Explicitly save the document part
                    doc.MainDocumentPart.Document.Save();
                }

                MessageBox.Show($"Document successfully created:\n{newFilePath}", "Success",
                              MessageBoxButton.OK, MessageBoxImage.Information);
                _lastGeneratedDocumentPath = newFilePath;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error creating document: {ex.Message}\n\nStack Trace:\n{ex.StackTrace}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }
        }
        public class SsiFormData
        {
            public string SelectedIndex { get; set; }
            public string DAGS { get; set; }
            public string DVAF{ get; set; }
            public string Date { get; set; }
            public string SelectedCategory { get; set; }
            public string SelectedZoneType { get; set; }
            public int ZDA { get; set; }
            public int ZDM { get; set; }
            public int ZA { get; set; }
            public int ZC { get; set; }
            public int ZF { get; set; }
        }

        private SsiFormData CollectFormData()
        {
            var data = new SsiFormData();

            if (_indexComboBox.SelectedItem is ComboBoxItem selectedItem)
                data.SelectedIndex = selectedItem.Content?.ToString();

            data.Date = DateTextBox?.Text ?? string.Empty; // ✅ safe
            data.DAGS = (CheckBox_6_2_1_3?.IsChecked == true) ? "1" : "0";
            data.DVAF = (CheckBox_6_2_1_14?.IsChecked == true) ? "1" : "0";

            if (SSI_A?.IsChecked == true) data.SelectedCategory = "A";
            else if (SSI_B?.IsChecked == true) data.SelectedCategory = "B";
            else if (SSI_C?.IsChecked == true) data.SelectedCategory = "C";
            else if (SSI_D?.IsChecked == true) data.SelectedCategory = "D";
            else if (SSI_E?.IsChecked == true) data.SelectedCategory = "E";

            if (ZoneType_1?.IsChecked == true) data.SelectedZoneType = "1";
            else if (ZoneType_2?.IsChecked == true) data.SelectedZoneType = "2a";
            else if (ZoneType_5?.IsChecked == true) data.SelectedZoneType = "2b";
            else if (ZoneType_3?.IsChecked == true) data.SelectedZoneType = "3";
            else if (ZoneType_4?.IsChecked == true) data.SelectedZoneType = "4";

            int.TryParse(NumericTextBox1?.Text, out int zda);
            int.TryParse(NumericTextBox2?.Text, out int zdm);
            int.TryParse(NumericTextBox3?.Text, out int za);
            int.TryParse(NumericTextBox4?.Text, out int zc);
            int.TryParse(NumericTextBox5?.Text, out int zf);

            data.ZDA = zda;
            data.ZDM = zdm;
            data.ZA = za;
            data.ZC = zc;
            data.ZF = zf;

            return data;
        }
        private void CheckBox_CheckedChanged(object sender, RoutedEventArgs e)
        {
            SaveFormDataToFile();
        }

        /// <summary>
        /// Saves the collected form data into CCF_details.txt inside project directory
        /// </summary>
        private void SaveFormDataToFile()
        {
            var data = CollectFormData();

            // Project base directory (bin/Debug/... by default during development)
            string projectDir = AppDomain.CurrentDomain.BaseDirectory;
            string filePath = Path.Combine(projectDir, "CCF_details.txt");

            using (StreamWriter writer = new StreamWriter(filePath, false)) // overwrite each time
            {
                writer.WriteLine("=== SSI Form Details ===");
                writer.WriteLine($"Selected Index: {data.SelectedIndex}");
                writer.WriteLine($"Date: {data.Date}");
                writer.WriteLine($"Category: {data.SelectedCategory}");
                writer.WriteLine($"Zone Type: {data.SelectedZoneType}");
                writer.WriteLine($"DAGS: {data.DAGS}");
                writer.WriteLine($"DVAF: {data.DVAF}");
                writer.WriteLine($"ZDA: {data.ZDA}");
                writer.WriteLine($"ZDM: {data.ZDM}");
                writer.WriteLine($"ZA: {data.ZA}");
                writer.WriteLine($"ZC: {data.ZC}");
                writer.WriteLine($"ZF: {data.ZF}");
            }
        }
        private string[] GetSelectedSectionsFromCheckboxFile()
        {
            string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "SelectedCheckbox.txt");
            List<string> sections = new List<string>();

            if (!File.Exists(filePath))
                return sections.ToArray();

            try
            {
                var lines = File.ReadAllLines(filePath);

                foreach (string line in lines)
                {
                    string trimmedLine = line.Trim();

                    // Skip empty lines and the "Selected Type:" line
                    if (string.IsNullOrWhiteSpace(trimmedLine) || trimmedLine.StartsWith("Selected Type:", StringComparison.OrdinalIgnoreCase))
                        continue;

                    // Add valid sections
                    if (trimmedLine.Equals("ERP", StringComparison.OrdinalIgnoreCase) ||
                        trimmedLine.Equals("ERT", StringComparison.OrdinalIgnoreCase) ||
                        trimmedLine.Equals("IGH", StringComparison.OrdinalIgnoreCase) ||
                        trimmedLine.Equals("ICPE", StringComparison.OrdinalIgnoreCase) ||
                        trimmedLine.Equals("HABITATION", StringComparison.OrdinalIgnoreCase))
                    {
                        sections.Add(trimmedLine.ToUpper());
                    }
                }

                return sections.ToArray();
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error reading SelectedCheckbox.txt: {ex.Message}");
                return sections.ToArray();
            }
        }
        private int GetNextSequentialNumber(string directoryPath, string projectName, string city)
        {
            try
            {
                if (!Directory.Exists(directoryPath))
                    return 1;

                // Get all .docx files in the directory
                var existingFiles = Directory.GetFiles(directoryPath, "*.docx");
                var numbers = new List<int>();

                foreach (var filePath in existingFiles)
                {
                    string fileName = Path.GetFileName(filePath);

                    // Pattern to match: NN-CCF SSI-ProjectName-City-Date-IND X.docx
                    var match = Regex.Match(fileName, @"^(\d{2})-CCF SSI-(.+?)-(.+?)-(\d{8})-IND [A-Z]\.docx$");

                    if (match.Success)
                    {
                        string fileProjectName = match.Groups[2].Value;
                        string fileCity = match.Groups[3].Value;

                        // Only consider files with same project name and city
                        if (fileProjectName.Equals(projectName, StringComparison.OrdinalIgnoreCase) &&
                            fileCity.Equals(city, StringComparison.OrdinalIgnoreCase))
                        {
                            if (int.TryParse(match.Groups[1].Value, out int fileNumber))
                            {
                                numbers.Add(fileNumber);
                            }
                        }
                    }
                }

                if (numbers.Count == 0)
                    return 1;

                return numbers.Max() + 1;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error determining sequential number: {ex.Message}", "Warning",
                              MessageBoxButton.OK, MessageBoxImage.Warning);
                return 1; // Fallback to 01 if there's an error
            }
        }
        private void ReplaceNow12WithSansObjetContent(Body body)
        {
            try
            {
                // Flatten all Runs to a list
                var runs = body.Descendants<Run>().ToList();

                for (int i = 0; i < runs.Count - 1; i++)
                {
                    var firstText = runs[i].GetFirstChild<Text>()?.Text;
                    var secondText = runs[i + 1].GetFirstChild<Text>()?.Text;

                    if (firstText != null && secondText != null && (firstText + secondText).Contains("Now12"))
                    {
                        string fullText = firstText + secondText;

                        // Determine replacement
                        string replacementText = (SansObjetCheckBox.IsChecked == true && !string.IsNullOrWhiteSpace(SansObjetTextBox.Text))
                            ? SansObjetTextBox.Text.Trim()
                            : "Sans objet";

                        // Create new Run
                        var newRun = new Run(
                            new RunProperties(
                                new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                                new FontSize() { Val = "20" }  // 10pt
                            ),
                            new Text(replacementText)
                        );

                        // Optional: color
                        if (SansObjetCheckBox.IsChecked == true)
                        {
                            newRun.RunProperties.Append(new DocumentFormat.OpenXml.Wordprocessing.Color() { Val = "000000" });
                        }

                        // Remove the old runs and insert the new one
                        runs[i].Parent.InsertBefore(newRun, runs[i]);
                        runs[i].Remove();
                        runs[i + 1].Remove();

                        // Break after first replacement
                        break;
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing 'Now12': {ex.Message}");
            }
        }


        private void ReplaceWantWithTypeTextBlocks(Body body)
        {
            try
            {
                // Determine replacement text based on checkbox status
                string replacementText;
                if (LocauxSommeilCheckBox.IsChecked == true)
                {
                    replacementText = $"{TypeTextBlock1.Text}, {TypeTextBlock2.Text}";
                }
                else
                {
                    replacementText = TypeTextBlock1.Text;
                }

                foreach (var paragraph in body.Descendants<Paragraph>())
                {
                    foreach (var run in paragraph.Elements<Run>())
                    {
                        foreach (var text in run.Elements<Text>())
                        {
                            if (text.Text.Contains("Want"))
                            {
                                // Split into parts based on the logic
                                string text1 = TypeTextBlock1.Text;
                                string text2 = LocauxSommeilCheckBox.IsChecked == true ? $", {TypeTextBlock2.Text}" : "";

                                // Create run for part 1
                                var runPart1 = new Run(
                                    new RunProperties(
                                        new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                                        new FontSize() { Val = "24" }, // 12pt
                                        new Bold(),
                                        new DocumentFormat.OpenXml.Wordprocessing.Color() { Val = "000000" }
                                    ),
                                    new Text(text1)
                                );

                                Run runPart2 = null;

                                // Only create part 2 if checkbox is checked
                                if (LocauxSommeilCheckBox.IsChecked == true)
                                {
                                    runPart2 = new Run(
                                        new RunProperties(
                                            new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                                            new FontSize() { Val = "20" }, // 10pt
                                            new DocumentFormat.OpenXml.Wordprocessing.Color() { Val = "000000" }
                                        ),
                                        new Text(text2)
                                    );
                                }

                                // Replace original text
                                run.RemoveAllChildren<Text>();
                                run.RemoveAllChildren<RunProperties>();
                                run.Append(runPart1);
                                if (runPart2 != null)
                                    run.Append(runPart2);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing 'Want': {ex.Message}");
            }
        }

        private void ReplaceLoveWithCategoryTextBlock(Body body)
        {
            try
            {
                // Search through all tables first
                foreach (var table in body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Table>())
                {
                    foreach (var row in table.Elements<TableRow>())
                    {
                        foreach (var cell in row.Elements<TableCell>())
                        {
                            foreach (var paragraph in cell.Elements<Paragraph>())
                            {
                                foreach (var run in paragraph.Elements<Run>())
                                {
                                    foreach (var text in run.Elements<Text>())
                                    {
                                        if (text.Text.Contains("Love"))
                                        {
                                            // Create formatted run properties
                                            var runProperties = new RunProperties(
                                                new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                                                new Bold(),
                                                new FontSize() { Val = "28" } // 14pt = 28 half-points
                                            );

                                            // Set color to #E41A36 (red)
                                            var color = new DocumentFormat.OpenXml.Wordprocessing.Color() { Val = "E41A36" };
                                            runProperties.Append(color);

                                            // Replace the text
                                            text.Text = text.Text.Replace("Love", CategoryTextBlock.Text);
                                            run.RunProperties = runProperties;
                                        }
                                    }
                                }
                            }
                        }
                    }
                }

                // Also search regular paragraphs (comprehensive replacement)
                foreach (var paragraph in body.Descendants<Paragraph>())
                {
                    foreach (var run in paragraph.Elements<Run>())
                    {
                        foreach (var text in run.Elements<Text>())
                        {
                            if (text.Text.Contains("Love"))
                            {
                                var runProperties = new RunProperties(
                                    new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                                    new Bold(),
                                    new FontSize() { Val = "20" } // 14pt = 28 half-points
                                );

                                var color = new DocumentFormat.OpenXml.Wordprocessing.Color() { Val = "000000" };
                                runProperties.Append(color);

                                text.Text = text.Text.Replace("Love", CategoryTextBlock.Text);
                                run.RunProperties = runProperties;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing 'Love': {ex.Message}");
            }
        }
        private void MainDesenfumageCheckBox_Changed(object sender, RoutedEventArgs e)
        {
            bool isChecked = MainDesenfumageCheckBox.IsChecked == true;

            // Set visibility of sub-checkboxes
            CheckBox_6_2_1_25.Visibility =
            CheckBox_6_2_1_26.Visibility =
            CheckBox_6_2_1_29.Visibility =
            CheckBox_6_2_1_30.Visibility = isChecked ? Visibility.Visible : Visibility.Collapsed;

            if (isChecked)
            {
                // Check all when main is checked
                CheckBox_6_2_1_25.IsChecked =
                CheckBox_6_2_1_26.IsChecked =
                CheckBox_6_2_1_29.IsChecked =
                CheckBox_6_2_1_30.IsChecked = true;
            }
            else
            {
                // Uncheck all when main is unchecked
                CheckBox_6_2_1_25.IsChecked =
                CheckBox_6_2_1_26.IsChecked =
                CheckBox_6_2_1_29.IsChecked =
                CheckBox_6_2_1_30.IsChecked = false;
            }
        }


        private void MainCompartmentCheckBox_Changed(object sender, RoutedEventArgs e)
        {
            bool isChecked = MainCompartmentCheckBox.IsChecked == true;

            // List of all child checkboxes
            var childCheckboxes = new[]
            {
        CheckBox_6_2_1_18,
        CheckBox_6_2_1_19,
        CheckBox_6_2_1_20,
        CheckBox_6_2_1_21,
        CheckBox_6_2_1_22,
        CheckBox_6_2_1_23
    };

            foreach (var cb in childCheckboxes)
            {
                cb.Visibility = isChecked ? Visibility.Visible : Visibility.Collapsed;

                // Only update checked state if main checkbox is changing
                cb.IsChecked = isChecked;
            }
        }

        private void HandleScenariosSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("Mai18Hun")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'Mai18Hun' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_18.IsChecked == true)
                {
                    // Extract just the heading text without the numbering
                    string headingText = ExtractHeadingText(TextBox_6_2_1_18.Text);

                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic - using extracted heading text
                CreateNumberedHeading(headingText, true),

                CreateNormalParagraph("\tEn cas de sollicitation de la détection automatique ou manuelle d'incendie, dans une zone de compartimentage (ZC), il sera procédé automatiquement à :"),
                CreateFormattedBullet("La fermeture automatique des portes battantes situées en recoupement des circulations communes ;"),
                CreateFormattedBullet("La fermeture automatique de clapets coupe-feu télécommandés disposés au franchissement des parois et planchers délimitant la zone de compartimentage.")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling scenarios section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // Helper method to extract just the heading text without numbering
        private string ExtractHeadingText(string fullText)
        {
            // Remove the "6.2.1.18" part and any extra spaces
            if (fullText.StartsWith("6.2.1.18"))
            {
                return fullText.Substring("6.2.1.18".Length).Trim();
            }if (fullText.StartsWith("6.2.1.19"))
            {
                return fullText.Substring("6.2.1.19".Length).Trim();
            }if (fullText.StartsWith("6.2.1.20"))
            {
                return fullText.Substring("6.2.1.20".Length).Trim();
            }if (fullText.StartsWith("6.2.1.21"))
            {
                return fullText.Substring("6.2.1.21".Length).Trim();
            }if (fullText.StartsWith("6.2.1.22"))
            {
                return fullText.Substring("6.2.1.22".Length).Trim();
            }if (fullText.StartsWith("6.2.1.23"))
            {
                return fullText.Substring("6.2.1.23".Length).Trim();
            }if (fullText.StartsWith("6.2.1.25"))
            {
                return fullText.Substring("6.2.1.25".Length).Trim();
            }if (fullText.StartsWith("6.2.1.26"))
            {
                return fullText.Substring("6.2.1.26".Length).Trim();
            }if (fullText.StartsWith("6.2.1.29"))
            {
                return fullText.Substring("6.2.1.29".Length).Trim();
            }if (fullText.StartsWith("6.2.1.30"))
            {
                return fullText.Substring("6.2.1.30".Length).Trim();
            }

            // If the text doesn't start with the expected numbering, return as is
            return fullText.Trim();
        }
        private void HandleAutoDoorsSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("Mai19Hun")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'Mai19Hun' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_19.IsChecked == true)
                {
                    // Extract just the heading text without the numbering
                    string headingText = ExtractHeadingText(TextBox_6_2_1_19.Text);

                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic - using extracted heading text
                CreateNumberedHeading(headingText, true),

                CreateNormalParagraph("\tLes portes de recoupement de circulation, maintenues ouvertes pour des raisons d'exploitation, seront à fermeture automatique, télécommandée par le SMSI (ou « Mode 2 » suivant l'arrêté du 22/03/2004 - Porte normalement ouverte équipée d'un système de retenue électromagnétique)."),
                CreateNormalParagraph("L'énergie électrique de télécommande sera transmise jusqu'aux DAS par le biais de lignes de télécommande (LT), à rupture de tension réalisées en câble de catégorie C2."),
                CreateNormalParagraph("Les portes disposées en limite de 2 zones de compartimentage seront pourvues de contacts de signalisation d'état de position de sécurité, à action mécanique. Cet état sera surveillé lors d'une commande mise en sécurité et reportées synthétiquement sur l'US de la fonction compartimentage sollicitée."),
                CreateNormalParagraph("A réception de l'ordre de mise en sécurité, la vitesse angulaire de fermeture des vantaux du DAS ne devra pas excéder 10 degrés par secondes. Dans tous les cas, la position de sécurité du DAS devra est atteinte en moins de 30 secondes."),
                CreateNormalParagraph("Les blocs-portes battantes à fermeture automatique seront conformes à la norme NF S 61-937-2 et bénéficieront du classement « NF-PORTE BOIS RESISTANT AU FEU » pour les portes bois (suivant référentiel de certification NF 131) ou « NF- PORTE RESISTANT AU FEU » pour les portes métalliques techniques (suivant référentiel de certification NF 277).")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling automatic doors section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleDasRearmSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("Mai21Hun")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'Mai21Hun' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_21.IsChecked == true)
                {
                    // Extract just the heading text without the numbering
                    string headingText = ExtractHeadingText(TextBox_6_2_1_21.Text);

                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic - using extracted heading text
                CreateNumberedHeading(headingText, true),

                CreateNormalParagraph("\tAprès réinitialisation du CMSI, le réarmement des DAS s'effectuera localement et manuellement :"),
                CreateNormalParagraph("- Pour les portes battantes, par simple poussée manuelle des vantaux, contre les déclencheurs électromagnétiques."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("Après réinitialisation du CMSI, le réarmement des DAS s'effectuera à distance électriquement :"),
                CreateNormalParagraph("- Pour les clapets coupe-feu."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("Compte tenu de l'architecture générale du SSI mise en œuvre (SSI de catégorie A), l'emploi des boitier A.R.I. (Anti-Réarmement involontaire) prévue par les dispositions de la norme NF S 61-937 n'est pas requis.")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling DAS rearm section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleFireDamperSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("Mai20Hun")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'Mai20Hun' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_20.IsChecked == true)
                {
                    // Extract just the heading text without the numbering
                    string headingText = ExtractHeadingText(TextBox_6_2_1_20.Text);

                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic - using extracted heading text
                CreateNumberedHeading(headingText, true),

                CreateNormalParagraph("\tLes installations de ventilation seront réalisées conformément aux dispositions prévues des articles CH1 à 42 du règlement de sécurité."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("Les dispositifs d'obturation sur les réseaux de ventilation de type clapets coupe-feu sur conduit seront mis en œuvre :"),
                CreateNormalParagraph("- Au droit des parois délimitant les zones de compartimentage ;"),
                CreateNormalParagraph("- Au droit des planchers délimitant les zones de compartimentage."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("Les CCF à mettre en œuvre auront un mode de fonctionnement de type télécommandé, à déclencheur électromagnétique à émission de tension 24 ou 48Vcc"),
                CreateNormalParagraph(""),
                CreateNormalParagraph("Les états de position d'attente et de « sécurité des DAS surveillés par le SMSI et reportées synthétiquement sur l'US de la fonction compartimentage sollicitée."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("Les mécanismes des CCF devront être accessibles et contrôlables. Les équipements seront facilement remplaçables."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("Les clapets coupe-feu seront conformes à la norme NF S 61-937-5 et admis à la marque NF.")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling fire damper section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleElevatorNonStopSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("Mai22Hun")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'Mai22Hun' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_22.IsChecked == true)
                {
                    // Extract just the heading text without the numbering
                    string headingText = ExtractHeadingText(TextBox_6_2_1_22.Text);

                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic - using extracted heading text
                CreateNumberedHeading(headingText, true),

                CreateNormalParagraph("\tEn vertu des dispositions règlementaires des articles J31 et J36, il sera procédé en cas d'incendie, au non-arrêt des cabines d'ascenseur desservant la zone (ZC) sinistrée."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("Le non-arrêt devra intervenir, pour la zone de compartimentage considérée, dans les conditions suivantes :"),
                CreateNormalParagraph("- Automatiquement, sur ordre de la détection automatique incendie installée dans les circulations communes ou locaux."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("Ou :"),
                CreateNormalParagraph("- Manuellement, sur action volontaire de l'organe de commande (bouton-poussoir), disposé sur la facette de l'UCMC du CMSI affecté à la fonction compartimentage."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("Pour chaque appareil élévateur, l'information sera transmise depuis le CMSI, par l'intermédiaire d'un contact sec inverseur (commun/repos/travail) issu d'un relais TBT."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("En aggravation du paragraphe 9.4 de la norme NF S 61-932, pour des raisons de maintenance, les relais ainsi que les matériels déportés du CMSI ne devront pas être installés dans gaines d'ascenseurs."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("La liaison de télécommande depuis le CMSI (ou d'un matériel déporté) jusqu'au relais sera à émission de tension, réalisée en câble rigide de catégorie CR1, surveillée aux coupures et courts-circuits dès lors que sa longueur excède 3m.")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling elevator non-stop section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleTechnicalShutdownSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("Mai23Hun")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'Mai23Hun' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_23.IsChecked == true)
                {
                    // Extract just the heading text without the numbering
                    string headingText = ExtractHeadingText(TextBox_6_2_1_23.Text);

                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic - using extracted heading text
                CreateNumberedHeading(headingText, true),

                CreateNormalParagraph("\tEn cas de fermeture de clapets télécommandés sur les réseaux aérauliques, disposés directement en amont ou aval d'une centrale de traitement d'air, il est procédé à la mise à l'arrêt de l'équipement technique impacté."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("L'interruption de fonctionnement de l'équipement sera réalisée directement, par coupure de l'énergie électrique, sur ordre du ou des clapets ayant quitté leur position d'attente.")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling technical shutdown section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleSmokeControlSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("Mai25Hun")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'Mai25Hun' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_25.IsChecked == true)
                {
                    // Extract just the heading text without the numbering
                    string headingText = ExtractHeadingText(TextBox_6_2_1_25.Text);

                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic - using extracted heading text
                CreateNumberedHeading(headingText, true),

                CreateNormalParagraph("\tLes DAS de désenfumage seront télécommandés à partir du CMSI, à émission de tension 24 et 48Vcc, avec obligation de surveillance des états de position « attente » et « sécurité », pour les dispositifs installés sur conduits collectifs (commun)."),
                CreateNormalParagraph("Les volets sur conduit (à portillon ou tunnel) seront conformes à la norme NF S 61-937-10."),
                CreateNormalParagraph("Les ouvrants télécommandés en façade seront conformes à la norme NF S 61-937-8.")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling smoke control section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleSmokeExhaustSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("Mai26Hun")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'Mai26Hun' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_26.IsChecked == true)
                {
                    // Extract just the heading text without the numbering
                    string headingText = ExtractHeadingText(TextBox_6_2_1_26.Text);

                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic - using extracted heading text
                CreateNumberedHeading(headingText, true),

                CreateNormalParagraph("\tLes DENFC à mettre en œuvre seront à télécommandés, à énergie intrinsèque (relâchement de câble acier), pneumatique, électrique."),
                CreateNormalParagraph("Les DENFC seront de type A (ouverture seule) ou type B (ouverture / fermeture) selon la norme NF EN 12101-2."),
                CreateNormalParagraph("Les DENFC seront conformes aux normes NF S 61-937-6, NF S 61-937-7.")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling smoke exhaust section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleVentilatorsSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("Mai29Hun")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'Mai29Hun' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_29.IsChecked == true)
                {
                    // Extract just the heading text without the numbering
                    string headingText = ExtractHeadingText(TextBox_6_2_1_29.Text);

                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic - using extracted heading text
                CreateNumberedHeading(headingText, true),

                CreateNormalParagraph("\tL'extraction des fumées dans une zone sera réalisée par la mise en route d'un ou plusieurs ventilateurs extracteur de fumées conformes à la norme EN 12101-3 installés en toiture, pilotés et surveillés individuellement par un coffret de relayage (DAS conforme à la norme NF S 61-937-9)."),
                CreateNormalParagraph("Chaque ventilateur de désenfumage sera alimenté par une liaison électrique de sécurité réalisée en câble résistant au feu (CR1), issue d'une dérivation amont du tableau général électrique de l'établissement."),
                CreateNormalParagraph("Les ventilateurs à 2 vitesses de fonctionnement de désenfumage, chacun des états de position de sécurité correspondant (pressostat) devra être signalé spécifiquement sur une US du CMSI."),
                CreateNormalParagraph("Les coffrets de relayage (DAS) seront installés en toiture terrasse au droit du ventilateur ou en VTP."),
                CreateNormalParagraph("Les matériels déportés du CMSI destinés à la télécommande et à la surveillance des coffrets de relayage seront positionnés à proximité immédiate des DAS, le cas échéant ils seront placés obligatoirement en VTP.")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling ventilators section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleFanStopControlSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("Mai30Hun")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'Mai30Hun' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_30.IsChecked == true)
                {
                    // Extract just the heading text without the numbering
                    string headingText = ExtractHeadingText(TextBox_6_2_1_30.Text);

                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic - using extracted heading text
                CreateNumberedHeading(headingText, true),

                CreateNormalParagraph("\tLes organes de commandes d'arrêt seront placés respectivement :"),
                CreateNormalParagraph("- Pour les ventilateurs sur conduits collectifs, à proximité immédiate du CMSI, voire installés dans l'enveloppe de ce dernier dans les conditions définies au paragraphe 9.3.2.2.1 de la norme NF S 61-932 ;"),
                CreateNormalParagraph("- Pour les ventilateurs sur conduit unitaire, dans la zone de désenfumage qu'ils desservent."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("Les organes de commande de mise à l'arrêt (commutateur à clé ou bouton-poussoir intégré sur l'UCMC), seront accessible au niveau II selon la norme NF S 61-931 par le personnel ayant une responsabilité particulière de sécurité."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("La commande sera commune à un ensemble de ventilateurs du même type (extracteurs ou insufflateurs) desservant une même zone de désenfumage (ZF)."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("L'énergie électrique nécessaire à la mise à l'arrêt des ventilateurs sera obligatoirement délivrée à partir de l'AES 48Vcc du SMSI."),
                CreateNormalParagraph(""),
                CreateNormalParagraph("Les liaisons électriques de commande jusqu'au coffret de relayage seront réalisées en câble rigide de catégorie CR1 (avec conducteurs de section minimale 1,5 mm²).")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling fan stop control section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleTechnicalStopSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("Nahimainahibolta")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'Nahimainahibolta' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_17.IsChecked == true)
                {
                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic
                CreateNumberedHeading("Arrêt technique lié à la fonction Evacuation", true),

                CreateNormalParagraph("\tSans objet à ce stade du projet.")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling technical stop section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleEmergencyExitsSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("TumKeseHo")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'TumKeseHo' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_15.IsChecked == true)
                {
                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic
                CreateNumberedHeading("Gestion des Issues de Secours (verrouillage électromagnétique)", true),

                CreateNormalParagraph("\tDes issues de secours seront maintenues verrouillées électromagnétiquement, pour des raisons d'exploitation (exemple : escaliers de secours utilisables uniquement en cas d'incendie, les issues donnant sur l'extérieur, les portes de recoupement en limite de la zone protégée)."),
                CreateNormalParagraph("En l'absence de surveillance visuelle directe et conformément aux dispositions règlementaires (MS60 §2), les issues à équiper devront se libérer automatiquement et sans temporisation (dès l'alarme restreinte), dans les conditions suivantes :"),
                CreateFormattedBullet("En cas de déclenchement de la détection incendie dans le bâtiment (automatique ou manuelle) ;"),
                CreateFormattedBullet("Sur action directe de la commande manuelle d'évacuation générale disposée sur l'UGA."),
                CreateNormalParagraph("Chaque issue de secours verrouillée sera équipée :"),
                CreateFormattedBullet("Un dispositif de verrouillage électromagnétique (ex. gâche, verrou, ventouse à arrachement, etc.), conforme à la norme NF S 61-937 (DAS) ;"),
                CreateFormattedBullet("Un asservissement réalisé depuis le CMSI, par une liaison de télécommande à rupture de tension 48V (sécurité positive), réalisé en câble rigide de catégorie C2 de section égale ou supérieure à 1,5mm² (ou câble souple 1 mm²) ;"),
                CreateFormattedBullet("Un dispositif de commande manuelle type déclencheur manuel, de couleur verte, placé au droit de l'issue verrouillée à une hauteur maximale comprise entre 0,90 et 1,30 mètre du sol fini, à fonction d'interrupteur, intercalé sur la ligne de télécommande du dispositif de verrouillage électromagnétique."),
                CreateNormalParagraph("A l'issue d'une évacuation générale, le réarmement des dispositifs de verrouillage ne pourra être obtenu, qu'après retour à état de veille (réarmement volontaire) du CMSI."),
                CreateNormalParagraph("A noter, en cas d'interface de système de gestion d'accès sur les portes à décondamner en cas d'incendie, la télécommande issue du CMSI devra être délivrée au DAS, uniquement dans les conditions fixées ci-après :"),
                CreateFormattedBullet("Par un contact sec libre de tout potentiel, issu directement du CMSI (ou d'un matériel déporté de ce dernier)"),
                CreateNormalParagraph("Ou :"),
                CreateFormattedBullet("Par l'intermédiaire d'un Dispositif Adaptateur de Commande (DAC) répondant aux exigences de la norme NF S 61-938.")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling emergency exits section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleEmergencyLightingSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("KuchBoloBhi")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'KuchBoloBhi' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_16.IsChecked == true)
                {
                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic
                CreateNumberedHeading("Eclairage de sécurité (allumage des BAES)", true),

                CreateNormalParagraph("\tL'établissement dispose d'une source de remplacement.")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling emergency lighting section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleDAGSIndicatorSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("MaiBhiTheek")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'MaiBhiTheek' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_3.IsChecked == true)
                {
                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering and underline
                CreateNumberedHeading("Diffuseurs d'Alarme Générale Sélective (DAGS)", true),

                CreateNormalParagraph("\tLes DAGS seront répartis dans l'ensemble de l'établissement afin de retransmettre les signaux d'alarme uniquement au personnel auquel cette information est destinée."),
                CreateNormalParagraph("Les DAGS seront disposés :"),
                CreateFormattedBullet("Dans les circulations de l'ensemble du bâtiment et dans certains locaux."),
                CreateNormalParagraph("Les DAGS se présenteront sous la forme d'un boitier plastique pour fixation murale, intégrant un dispositif électro-acoustique (haut-parleur) permettant l'émission d'un signal sonore de type son continu d'une puissance de 60 dBA minimum à 1 m (distinct du signal d'alarme générale)."),
                CreateNormalParagraph("Le signal sonore pourra être complété éventuellement d'une signalisation lumineuse, par voyant de couleur rouge."),
                CreateNormalParagraph("Le boitier de l'appareil ne devra pas comporter d'inscription visible permettant aux personnes non destinataires de l'AGS de comprendre la signification du signal émis."),
                CreateNormalParagraph("Les DAGS seront positionnés à une hauteur minimale de 2,25 mètres dans les parties accessibles au public, 2,10 mètres dans le cas contraire."),
                CreateNormalParagraph("Les DAGS seront télécommandés à partir du CMSI, à émission de tension 48 Vcc."),
                CreateNormalParagraph("Les liaisons électriques seront réalisées obligatoirement, en câble rigide de catégorie C1-CR1, ces dernières seront surveillées contre les coupures et court-circuit."),
                CreateNormalParagraph("Les DAGS seront conformes aux normes NF S 61-936 et seront admis à la marque « Composant NF-SSI ».")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling DAGS indicator section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private Paragraph CreateNumberedHeading(string text, bool underline = false)
        {
            var paragraph = new Paragraph(
                new ParagraphProperties(
                    // Auto-numbering properties
                    new NumberingProperties(
                        new NumberingLevelReference() { Val = 3 }, // Level 4 (0-based index)
                        new NumberingId() { Val = 43 } // Use the existing numbering ID from your document
                    ),
                    new Justification() { Val = JustificationValues.Both }, // Justified alignment
                    new SpacingBetweenLines() { After = "120" }, // Space after paragraph
                    new ParagraphMarkRunProperties(
                        new RunProperties(
                            new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                            new FontSize() { Val = "20" },
                            new Italic()
                        )
                    )
                )
            );

            // First run for the numbering (this will be auto-generated but we set its properties)
            var numberingRun = new Run(
                new RunProperties(
                    new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                    new FontSize() { Val = "20" },
                    new Italic()
                )
            );
            // Note: The actual numbering text is auto-generated by Word

            // Tab run for spacing
            var tabRun = new Run(
                new RunProperties(
                    new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                    new FontSize() { Val = "20" },
                    new Italic()
                ),
                new TabChar()
            );

            // Text run for the heading content
            var textRun = new Run(
                new RunProperties(
                    new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                    new FontSize() { Val = "20" },
                    new Underline() { Val = underline ? UnderlineValues.Single : UnderlineValues.None },
                    new Italic()
                ),
                new Text(text)
            );

            paragraph.Append(numberingRun);
            
            paragraph.Append(textRun);

            return paragraph;
        }
        private void HandleDVAFIndicatorSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("MaiTheek")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'MaiTheek' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_2_1_14.IsChecked == true)
                {
                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                // Main heading with auto-numbering, underline, and italic
                CreateNumberedHeading("Diffuseurs Visuels d'Alarme Feu (DVAF)", true),

                CreateNormalParagraph("\tAfin de tenir compte des personnes en situation de handicap, l'alarme générale sera complétée d'une signalisation lumineuse clignotante, de couleur rouge, diffusée dans les lieux fréquentés isolément par les personnes sourdes ou malentendes (vestiaires et sanitaires du personnel)."),
                CreateNormalParagraph("La signalisation lumineuse sera émise à partir de Dispositifs Visuels d'Alarme Feu."),
                CreateNormalParagraph("Les DVAF seront installés dans le respect des volumes de couverture lumineuses déclarés par les fabricants, pour chacun des types d'appareil à installer (catégorie W- Mural, catégorie C – Plafonnier)."),
                CreateNormalParagraph("Les DVAF seront conformes à la norme NF EN 54-23 et admis à la marque Composant NF-SSI."),
                CreateNormalParagraph("Ces liaisons électriques des DSAF seront réalisées en câble rigide de catégorie CR1 (ou C2 placé en cheminement technique protégé).")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling DVAF indicator section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleTREIndicatorSection(Body body)
        {
            try
            {
                // Find the placeholder paragraph
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("OrSunaoKeseHo")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text 'OrSunaoKeseHo' not found in document",
                                  "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();

                if (CheckBox_6_1_5.IsChecked == true) // Assuming you have a checkbox named CheckBox_6_1_5
                {
                    // Create the full content when checkbox is checked
                    var newContent = new List<OpenXmlElement>
            {
                CreateSectionHeader("6.1.5\t\t\t\tTableaux Répétiteurs d'Exploitation (TRE)"),
                CreateNormalParagraph("\tEn vertu de l'article J37 du règlement de sécurité Incendie, des Tableaux Répétiteur d'Exploitation assurant par un affichage rétroéclairé d'un texte de localisation de la zone de détection et de l'identification de l'élément (DAI ou DM) sollicité en alarme feu (ou de dérangement) seront installés, à chaque niveau, dans un emplacement réservé au personnel."),
                CreateNormalParagraph("Les tableaux répétiteurs du SDI comporteront à minima les signalisations lumineuses suivantes :"),
                CreateFormattedBullet("Voyant vert - Sous tension ;"),
                CreateFormattedBullet("Voyant rouge - Alarme feu ;"),
                CreateFormattedBullet("Voyant jaune - Dérangement ;"),
                CreateFormattedBullet("Voyant jaune - Défaut liaison."),
                CreateNormalParagraph("Les indications seront aisément accessibles et visibles."),
                CreateNormalParagraph("Le manque total d'alimentation de fonctionnement d'un TRE devra être signalé par un indication lumineuse pendant un heure au minimum. Cette signalisation ne sera pas acquittable."),
                CreateNormalParagraph("Le changement d'état d'une signalisation lumineuse sera accompagné d'une signalisation sonore (son continu)."),
                CreateNormalParagraph("L'acquittement de signal sera réalisé par une commande manuelle libellée « Arrêt signal sonore » accessible au niveau I tel que visé à la norme NF S 61-931 (personne exerçant une responsabilité particulière de sécurité)."),
                CreateNormalParagraph("Les TRE seront raccordés au matériel central (ECS) par du câble de catégorie CR1.")
            };

                    // Insert new content
                    OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                    foreach (var element in newContent)
                    {
                        currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                    }
                }
                // When checkbox is unchecked, we just remove the placeholder (no content added)
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling TRE indicator section: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void ReplaceZoneDefinitions(Body body)
        {
            try
            {
                var placeholder = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => Normalize(GetParagraphText(p)).Contains(Normalize("HelloEveryOneHowAreYou")));

                if (placeholder == null)
                {
                    MessageBox.Show("Placeholder text not found in document", "Warning",
                                  MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
                int result = 0;

                if (int.TryParse(NumericTextBox1.Text, out int value1) &&
                    int.TryParse(NumericTextBox2.Text, out int value2))
                {
                    result = value1 +value2;
                }
                //else
                //{
                //    MessageBox.Show("Please enter valid numeric values in both fields.");
                //}

                // Store references before removal
                var parent = placeholder.Parent;
                var previousSibling = placeholder.PreviousSibling();
                placeholder.Remove();
                
                // Create new content - NOTE: Create NEW RunProperties for each element
                var newContent = new List<OpenXmlElement>
        {
            // Heading
            new Paragraph(
                new ParagraphProperties(new SpacingBetweenLines() { After = "100" }),
                new Run(new RunProperties(
                    new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                    new FontSize() { Val = "20" },
                    new Bold()),
                    new Text("5.2.\tDéfinition particulière"))),
            
            // Intro text
            new Paragraph(
                new ParagraphProperties(),
                new Run(new RunProperties(
                    new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                    new FontSize() { Val = "20" }),
                    new Text("Les zones sont définies de la manière suivante :"))),
            
            // Bullet points - each creates its own RunProperties
            CreateFormattedBullet($"{result} Zones de Détection ZD (décomposées en {NumericTextBox2.Text} ZDM et {NumericTextBox1.Text} ZDA) ;"),
            CreateFormattedBullet($"{NumericTextBox3.Text} Zone de diffusion d'Alarme (identifiée ZA {NumericTextBox3.Text}) ;"),
            CreateFormattedBullet($"{NumericTextBox4.Text} Zones de Compartimentage (identifiées ZC1 à {NumericTextBox4.Text}) ;"),
            CreateFormattedBullet($"{NumericTextBox5.Text} Zones de désenfumage ZF (identifiées ZF1 à {NumericTextBox5.Text}).")
        };

                // Insert new content
                OpenXmlElement currentInsertionPoint = previousSibling ?? parent;
                foreach (var element in newContent)
                {
                    currentInsertionPoint = parent.InsertAfter(element, currentInsertionPoint);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error replacing zone definitions: {ex.Message}\n\n{ex.StackTrace}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        //private void UpdateTableOfContents(string filePath)
        //{
        //    Word.Application wordApp = null;
        //    Word.Document doc = null;

        //    try
        //    {
        //        wordApp = new Word.Application();
        //        wordApp.Visible = false;
        //        wordApp.ScreenUpdating = false;

        //        doc = wordApp.Documents.Open(filePath);

        //        // Update TOC
        //        if (doc.TablesOfContents.Count > 0)
        //        {
        //            foreach (Word.TableOfContents toc in doc.TablesOfContents)
        //            {
        //                toc.Update();
        //            }
        //        }

        //        // Update TOC Styles (TOC 1, TOC 2, ...)
        //        foreach (Word.Style style in doc.Styles)
        //        {
        //            if (style.NameLocal.StartsWith("TOC"))
        //            {
        //                style.Font.Name = "Arial";
        //                style.Font.Size = 10;

        //                if (style.NameLocal == "TOC 1")
        //                {
        //                    style.Font.Bold = 1;
        //                }
        //                else
        //                {
        //                    style.Font.Bold = 0;
        //                }
        //            }
        //        }

        //        doc.Save();
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show($"Error updating TOC: {ex.Message}\n\nStack Trace:\n{ex.StackTrace}");
        //    }
        //    finally
        //    {
        //        if (doc != null)
        //        {
        //            doc.Close(false);
        //            Marshal.ReleaseComObject(doc);
        //        }
        //        if (wordApp != null)
        //        {
        //            wordApp.Quit(false);
        //            Marshal.ReleaseComObject(wordApp);
        //        }
        //    }
        //}

        private Paragraph CreateFormattedBullet(string text)
        {
            // Create run properties: Arial, size 10pt, not bold
            var runProperties = new RunProperties(
                new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                new FontSize() { Val = "20" } // 10pt = 20 half-points
            );

            // Prepend the dash (-) as the bullet
            var bulletText = "- " + text;

            return new Paragraph(
                new ParagraphProperties(
                    new Indentation() { Left = "720", Hanging = "360" }
                ),
                new Run(runProperties, new Text(bulletText))
            );
        }

        private Paragraph CreateBulletParagraph(string text, int level = 0)
        {
            return new Paragraph(
                new ParagraphProperties(
                    new NumberingProperties(
                        new NumberingLevelReference() { Val = level },
                        new NumberingId() { Val = 1 }),
                    new Indentation() { Left = (level * 720).ToString() }),
                new Run(
                    new Text(text)));
        }
        //private void ReplaceNotApplicable(Body body)
        //{
        //    try
        //    {
        //        if (string.IsNullOrWhiteSpace(newTextBox.Text) ||
        //            newTextBox.Text.Trim().Equals("Sans objet", StringComparison.OrdinalIgnoreCase))
        //        {
        //            return;
        //        }

        //        // Get all paragraphs in the document
        //        var allParagraphs = body.Descendants<Paragraph>().ToList();

        //        // Find the first occurrence of "Sans objet" (case insensitive)
        //        Paragraph targetParagraph = allParagraphs.FirstOrDefault(p =>
        //            Normalize(GetParagraphText(p)).Contains("sans objet"));

        //        if (targetParagraph != null)
        //        {
        //            // Simple replacement preserving formatting
        //            var firstRun = targetParagraph.Elements<Run>().FirstOrDefault() ?? new Run();
        //            firstRun.RemoveAllChildren<Text>();
        //            firstRun.AppendChild(new Text(newTextBox.Text));

        //            // Remove any additional runs
        //            foreach (var extraRun in targetParagraph.Elements<Run>().Skip(1).ToList())
        //            {
        //                extraRun.Remove();
        //            }
        //        }
        //        else
        //        {
        //            MessageBox.Show("Could not find 'Sans objet' in the document.",
        //                          "Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show($"Error replacing 'Sans objet': {ex.Message}",
        //                      "Error", MessageBoxButton.OK, MessageBoxImage.Error);
        //    }
        //}
        private void ReplaceEquipmentList(Body body)
        {
            try
            {
                // Find placeholder paragraph
                var targetParagraph = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => GetParagraphText(p).Contains("YehKiahorhaha"));

                if (targetParagraph == null)
                {
                    MessageBox.Show("Placeholder not found in document", "Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Get parent and reference for insertion
                OpenXmlElement parent = targetParagraph.Parent;
                OpenXmlElement reference = targetParagraph.PreviousSibling();
                targetParagraph.Remove();

                // Create and insert elements in order
                var heading = CreateHeadingParagraph();
                var intro = CreateIntroParagraph();

                // Insert heading and intro
                OpenXmlElement lastInserted = parent.InsertAfter(heading, reference);
                lastInserted = parent.InsertAfter(intro, lastInserted);

                // Check if TextBox content is different from original
                bool hasCustomContent = !string.IsNullOrWhiteSpace(TextBox1.Text) &&
                                      !TextBox1.Text.Trim().Equals(originalText1.Trim(), StringComparison.OrdinalIgnoreCase);

                if (hasCustomContent)
                {
                    var bulletPoints = ProcessTextBoxContent(TextBox1.Text);
                    var footnote = CreateFootnoteParagraph();

                    foreach (var bullet in bulletPoints)
                    {
                        lastInserted = parent.InsertAfter(bullet, lastInserted);
                    }

                    parent.InsertAfter(footnote, lastInserted);
                }
                else
                {
                    // Add "sans objet" bullet point when content is unchanged
                    var sansObjetBullet = CreateBulletPoint("sans objet");
                    var footnote = CreateFootnoteParagraph();

                    lastInserted = parent.InsertAfter(sansObjetBullet, lastInserted);
                    parent.InsertAfter(footnote, lastInserted);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private List<Paragraph> ProcessTextBoxContent(string textBoxContent)
        {
            var bulletPoints = new List<Paragraph>();

            // Process custom TextBox content
            var lines = textBoxContent.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries)
                .Where(line => !string.IsNullOrWhiteSpace(line))
                .ToList();

            foreach (var line in lines)
            {
                // Skip the original text if it's present in the TextBox
                if (line.Trim().Equals(originalText1.Trim(), StringComparison.OrdinalIgnoreCase))
                    continue;

                var cleanLine = line.Trim()
                                  .TrimStart('-', '•', ' ', '1', '2', '3', '.', '\t')
                                  .Trim();
                bulletPoints.Add(CreateBulletPoint(cleanLine));
            }

            return bulletPoints;
        }
        private Paragraph CreateHeadingParagraph()
        {
            return new Paragraph(
                new ParagraphProperties(
                    new ParagraphStyleId() { Val = "Heading4" },
                    new SpacingBetweenLines() { After = "120" } // 6pt spacing
                ),
                new Run(
                    new RunProperties(
                        new Bold(),
                        new Italic(),
                        new RunFonts() { Ascii = "Arial" },
                        new FontSize() { Val = "20" },
                        new Underline() { Val = UnderlineValues.None }// 10pt
                    ),
                    new Text("4.3.2\tExploitation locale")
                )
            );
        }

        private Paragraph CreateIntroParagraph()
        {
            return new Paragraph(
                new ParagraphProperties(
                    new SpacingBetweenLines() { After = "120" }
                ),
                new Run(
                    new RunProperties(
                        new RunFonts() { Ascii = "Arial" },
                        new FontSize() { Val = "20" }
                    ),
                    new Text("Des tableaux répétiteurs d'exploitation complètent l'exploitation des matériels centraux. Ces équipements sont disposés respectivement :")
                )
            );
        }

        private Paragraph CreateBulletPoint(string text)
        {
            string cleanText = Regex.Replace(text, @"^\d+\.?\s*", "").Trim();

            return new Paragraph(
                new ParagraphProperties(
                    new Indentation() { Left = "720", Hanging = "360" }
                ),
                new Run(
                    new RunProperties(
                        new RunFonts() { Ascii = "Arial" },
                        new FontSize() { Val = "20" }
                    ),
                    new Text("• " + cleanText)
                )
            );
        }


        private Paragraph CreateFootnoteParagraph()
        {
            return new Paragraph(
                new ParagraphProperties(
                    new SpacingBetweenLines() { Before = "120" }
                ),
                new Run(
                    new RunProperties(
                        new RunFonts() { Ascii = "Arial" },
                        new FontSize() { Val = "20" }
                    ),
                    new Text("(voir paragraphes 6.1.6 et 6.2.2 ci-après)")
                )
            );
        }

       


        

       
        private Paragraph CreateBullet(string text)
        {
            return new Paragraph(
                new ParagraphProperties(
                    new NumberingProperties(
                        new NumberingLevelReference() { Val = 0 },
                        new NumberingId() { Val = 1 } // Ensure this numbering ID is defined in your document!
                    ),
                    new Indentation() { Left = "720", Hanging = "360" }
                ),
                new Run(
                    new RunProperties(
                        new RunFonts() { Ascii = "Arial" },
                        new FontSize() { Val = "20" }
                    ),
                    new Text(text)
                )
            );
        }

        private Paragraph CreatePlainParagraph(string text)
        {
            return new Paragraph(
                new ParagraphProperties(),
                new Run(
                    new RunProperties(
                        new RunFonts() { Ascii = "Arial" },
                        new FontSize() { Val = "20" } // 10pt
                    ),
                    new Text(text)
                )
            );
        }

        private Paragraph CreateBulletParagraph(string text)
        {
            return new Paragraph(
                new ParagraphProperties(
                    new NumberingProperties(
                        new NumberingLevelReference() { Val = 0 },
                        new NumberingId() { Val = 1 } // Bullet style
                    )
                ),
                new Run(
                    new RunProperties(
                        new RunFonts() { Ascii = "Arial" },
                        new FontSize() { Val = "20" } // 10pt
                    ),
                    new Text(text)
                )
            );
        }

        private Dictionary<string, Dictionary<string, string>> ParseCategoryDetails()
        {
            var allCategoryDetails = new Dictionary<string, Dictionary<string, string>>();
            string currentCategory = null;

            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string categoryFilePath = Path.Combine(projectDirectory, "CATEGORY.txt");

                if (File.Exists(categoryFilePath))
                {
                    foreach (var line in File.ReadAllLines(categoryFilePath))
                    {
                        // Skip empty lines
                        if (string.IsNullOrWhiteSpace(line))
                            continue;

                        // Check for category section headers like [CategoryA]
                        if (line.Trim().StartsWith("[") && line.Trim().EndsWith("]"))
                        {
                            currentCategory = line.Trim().Trim('[', ']').ToUpper();
                            if (!allCategoryDetails.ContainsKey(currentCategory))
                            {
                                allCategoryDetails[currentCategory] = new Dictionary<string, string>();
                            }
                            continue;
                        }

                        // Only process key-value pairs if we're inside a category section
                        if (currentCategory != null)
                        {
                            var parts = line.Split(new[] { ':' }, 2);
                            if (parts.Length == 2)
                            {
                                string key = parts[0].Trim();
                                string value = parts[1].Trim();
                                allCategoryDetails[currentCategory][key] = value;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error parsing CATEGORY.txt: {ex.Message}");
            }

            return allCategoryDetails;
        }

        private void ReplaceCategorySection(Body body)
        {
            try
            {
                // Get the selected category from CHECKED.txt
                // Get the selected category from CHECKED.txt
                string selectedCategory = GetSelectedCategoryFromCheckedFile();

                // Parse category details
                var allCategoryDetails = ParseCategoryDetails();

                Dictionary<string, string> selectedCategoryDetails = new Dictionary<string, string>();

                if (!string.IsNullOrEmpty(selectedCategory))
                {
                    // Convert A/B/C/D → CATEGORYA/CATEGORYB/etc.
                    string categoryKey = "CATEGORY" + selectedCategory;

                    if (allCategoryDetails.ContainsKey(categoryKey))
                    {
                        selectedCategoryDetails = allCategoryDetails[categoryKey];
                    }
                }

                // Fallback if still nothing
                if (selectedCategoryDetails.Count == 0)
                {
                    selectedCategoryDetails.Add("Default", " ");
                }


                // Find all paragraphs that contain YehCategorywala
                var paragraphs = body.Descendants<Paragraph>().Where(p => p.InnerText.Contains("YehCategorywala")).ToList();

                foreach (var categoryParagraph in paragraphs)
                {
                    // Get the parent of the current paragraph
                    OpenXmlElement parent = categoryParagraph.Parent;

                    if (parent != null)
                    {
                        // Create common run properties for Arial font and size 10
                        RunProperties commonRunProperties = new RunProperties(
                            new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                            new FontSize() { Val = "20" } // 20 half-points = 10 points
                        );

                        // Create bullet points for all category texts with center alignment
                        foreach (var category in selectedCategoryDetails)
                        {
                            // Skip empty values
                            if (string.IsNullOrWhiteSpace(category.Value))
                                continue;

                            var bulletRun = new Run(commonRunProperties.Clone() as RunProperties, new Text($"-   {category.Value}"));
                            var bulletParagraph = new Paragraph(bulletRun);

                            // Center alignment and indentation
                            var paragraphProperties = new ParagraphProperties(
                                new Justification() { Val = JustificationValues.Center },
                                new Indentation() { Left = "720" } // 0.5 inch indentation
                            );
                            bulletParagraph.PrependChild(paragraphProperties);

                            parent.InsertBefore(bulletParagraph, categoryParagraph);
                        }

                        // Remove the original YehCategorywala paragraph
                        parent.RemoveChild(categoryParagraph);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing Category section: {ex.Message}");
            }
        }

        private string GetSelectedCategoryFromCheckedFile()
        {
            string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "CHECKED.txt");

            if (!File.Exists(filePath))
                return null;

            try
            {
                var lines = File.ReadAllLines(filePath);

                foreach (string line in lines)
                {
                    string trimmedLine = line.Trim();

                    // Look for the "Checked SSI:" pattern
                    if (trimmedLine.StartsWith("Checked SSI:", StringComparison.OrdinalIgnoreCase))
                    {
                        string categoryKey = trimmedLine.Replace("Checked SSI:", "").Trim();
                        return categoryKey.ToUpper(); // Return A, B, C, D, or E
                    }
                }

                return null; // No selected category found
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error reading CHECKED.txt: {ex.Message}");
                return null;
            }
        }

        private Dictionary<string, string> ParseProjectDetails()
        {
            var details = new Dictionary<string, string>();
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string detailsDirectory = Path.Combine(projectDirectory, "ProjectDetails");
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
        private Dictionary<string, Dictionary<string, string>> ParseSettingsFile()
        {
            var settings = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);

            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string settingsPath = Path.Combine(projectDirectory, "Settings.txt");

                if (!File.Exists(settingsPath))
                    return settings;

                string currentSection = null;

                foreach (var rawLine in File.ReadAllLines(settingsPath))
                {
                    string line = rawLine.Trim();

                    if (string.IsNullOrWhiteSpace(line) || line.StartsWith(";") || line.StartsWith("#"))
                        continue;

                    // Section header [ERP]
                    if (line.StartsWith("[") && line.EndsWith("]"))
                    {
                        currentSection = line.Substring(1, line.Length - 2).Trim();
                        if (!settings.ContainsKey(currentSection))
                            settings[currentSection] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    }
                    // Key-value pair
                    else if (currentSection != null)
                    {
                        var parts = line.Split(new[] { ':' }, 2);
                        if (parts.Length == 2)
                        {
                            string key = parts[0].Trim();
                            string value = parts[1].Trim();
                            settings[currentSection][key] = value;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error parsing settings file: {ex.Message}");
            }

            return settings;
        }
        private void ReplaceERTSection(Body body)
        {
            try
            {
                // Parse settings to get ERT information
                var settings = ParseSettingsFile();

                // Get ERT section data
                string ertText = "sans objet";

                if (settings.ContainsKey("ERT"))
                {
                    if (settings["ERT"].ContainsKey("ERTTEXT") && !string.IsNullOrWhiteSpace(settings["ERT"]["ERTTEXT"]))
                        ertText = settings["ERT"]["ERTTEXT"];
                }

                // Find all paragraphs that contain ERTSECTION
                var paragraphs = body.Descendants<Paragraph>().Where(p => p.InnerText.Contains("ERTSECTION")).ToList();

                foreach (var ertParagraph in paragraphs)
                {
                    // Get the parent of the current paragraph (could be body, table cell, etc.)
                    OpenXmlElement parent = ertParagraph.Parent;

                    if (parent != null)
                    {
                        // Create common run properties for Arial font and size 10
                        RunProperties commonRunProperties = new RunProperties(
                            new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                            new FontSize() { Val = "20" } // 20 half-points = 10 points
                        );

                        // Create the title paragraph with underline
                        var titleRun = new Run();
                        titleRun.RunProperties = new RunProperties(
                            new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                            new FontSize() { Val = "20" },
                            new Underline() { Val = UnderlineValues.Single }
                        );
                        titleRun.Append(new Text("Établissement Recevant des Travailleurs:"));

                        var titleParagraph = new Paragraph(titleRun);

                        // Create bullet point with proper indentation
                        var bulletRun = new Run(commonRunProperties.Clone() as RunProperties, new Text($"-   {ertText}"));
                        var bulletParagraph = new Paragraph(bulletRun);

                        // Add indentation to bullet point (720 twips = 0.5 inch)
                        var indent = new ParagraphProperties(
                            new Indentation() { Left = "720" } // 0.5 inch indentation
                        );
                        bulletParagraph.PrependChild(indent);

                        // Insert the new content before removing the old one
                        parent.InsertBefore(titleParagraph, ertParagraph);
                        parent.InsertBefore(bulletParagraph, ertParagraph);

                        // Remove the original ERTSECTION paragraph
                        parent.RemoveChild(ertParagraph);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing ERT section: {ex.Message}");
            }
        }
        private void ReplaceICPESection(Body body)
        {
            try
            {
                // Parse settings to get ICPE information
                var settings = ParseSettingsFile();

                // Get ICPE section data
                string icpeText = "sans objet";

                if (settings.ContainsKey("ICPE"))
                {
                    if (settings["ICPE"].ContainsKey("ICPETEXT") && !string.IsNullOrWhiteSpace(settings["ICPE"]["ICPETEXT"]))
                        icpeText = settings["ICPE"]["ICPETEXT"];
                }

                // Find all paragraphs that contain ICPESECTION
                var paragraphs = body.Descendants<Paragraph>().Where(p => p.InnerText.Contains("ICPESECTION")).ToList();

                foreach (var icpeParagraph in paragraphs)
                {
                    // Get the parent of the current paragraph (could be body, table cell, etc.)
                    OpenXmlElement parent = icpeParagraph.Parent;

                    if (parent != null)
                    {
                        // Create common run properties for Arial font and size 10
                        RunProperties commonRunProperties = new RunProperties(
                            new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                            new FontSize() { Val = "20" } // 20 half-points = 10 points
                        );

                        // Create the title paragraph with underline
                        var titleRun = new Run();
                        titleRun.RunProperties = new RunProperties(
                            new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                            new FontSize() { Val = "20" },
                            new Underline() { Val = UnderlineValues.Single }
                        );
                        titleRun.Append(new Text("Installation Classée pour la Protection de l'Environnement:"));

                        var titleParagraph = new Paragraph(titleRun);

                        // Create bullet point with proper indentation
                        var bulletRun = new Run(commonRunProperties.Clone() as RunProperties, new Text($"-   {icpeText}"));
                        var bulletParagraph = new Paragraph(bulletRun);

                        // Add indentation to bullet point (720 twips = 0.5 inch)
                        var indent = new ParagraphProperties(
                            new Indentation() { Left = "720" } // 0.5 inch indentation
                        );
                        bulletParagraph.PrependChild(indent);

                        // Insert the new content before removing the old one
                        parent.InsertBefore(titleParagraph, icpeParagraph);
                        parent.InsertBefore(bulletParagraph, icpeParagraph);

                        // Remove the original ICPESECTION paragraph
                        parent.RemoveChild(icpeParagraph);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing ICPE section: {ex.Message}");
            }
        }
        private void ReplaceHABITATIONSection(Body body)
        {
            try
            {
                // Parse settings to get Habitation information
                var settings = ParseSettingsFile();

                // Get Habitation section data
                string habitText = "sans objet";
                var familleTexts = new List<string>();

                if (settings.ContainsKey("Habitation"))
                {
                    // Get HABITEXT
                    if (settings["Habitation"].ContainsKey("HABITEXT") && !string.IsNullOrWhiteSpace(settings["Habitation"]["HABITEXT"]))
                        habitText = settings["Habitation"]["HABITEXT"];

                    // Get all FAMILLE texts (FAMILLE1TEXT, FAMILLE2TEXT, FAMILLE3ATEXT, FAMILLE3BTEXT, FAMILLE4BTEXT, etc.)
                    foreach (var key in settings["Habitation"].Keys)
                    {
                        if (key.StartsWith("FAMILLE", StringComparison.OrdinalIgnoreCase) &&
                            key.EndsWith("TEXT", StringComparison.OrdinalIgnoreCase))
                        {
                            string familleValue = settings["Habitation"][key];
                            if (!string.IsNullOrWhiteSpace(familleValue))
                            {
                                familleTexts.Add(familleValue);
                            }
                        }
                    }
                }

                // If no famille texts found, add a default
                if (familleTexts.Count == 0)
                {
                    familleTexts.Add(" ");
                }

                // Find all paragraphs that contain HABITATIONSECTION
                var paragraphs = body.Descendants<Paragraph>().Where(p => p.InnerText.Contains("HABITATIONSECTION")).ToList();

                foreach (var habitationParagraph in paragraphs)
                {
                    // Get the parent of the current paragraph (could be body, table cell, etc.)
                    OpenXmlElement parent = habitationParagraph.Parent;

                    if (parent != null)
                    {
                        // Create common run properties for Arial font and size 10
                        RunProperties commonRunProperties = new RunProperties(
                            new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                            new FontSize() { Val = "20" } // 20 half-points = 10 points
                        );

                        // Create the title paragraph with underline
                        var titleRun = new Run();
                        titleRun.RunProperties = new RunProperties(
                            new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                            new FontSize() { Val = "20" },
                            new Underline() { Val = UnderlineValues.Single }
                        );
                        titleRun.Append(new Text("Habitation:"));

                        var titleParagraph = new Paragraph(titleRun);

                        // Create bullet point for HABITEXT with proper indentation
                        var habitBulletRun = new Run(commonRunProperties.Clone() as RunProperties, new Text($"-   {habitText}"));
                        var habitBulletParagraph = new Paragraph(habitBulletRun);

                        // Add indentation to bullet point (720 twips = 0.5 inch)
                        var habitIndent = new ParagraphProperties(
                            new Indentation() { Left = "720" } // 0.5 inch indentation
                        );
                        habitBulletParagraph.PrependChild(habitIndent);

                        // Insert the title and main habit text
                        parent.InsertBefore(titleParagraph, habitationParagraph);
                        parent.InsertBefore(habitBulletParagraph, habitationParagraph);

                        // Create bullet points for all FAMILLE texts
                        foreach (var familleText in familleTexts)
                        {
                            var familleBulletRun = new Run(commonRunProperties.Clone() as RunProperties, new Text($"-   {familleText}"));
                            var familleBulletParagraph = new Paragraph(familleBulletRun);

                            // Add indentation to bullet point (720 twips = 0.5 inch)
                            var familleIndent = new ParagraphProperties(
                                new Indentation() { Left = "720" } // 0.5 inch indentation
                            );
                            familleBulletParagraph.PrependChild(familleIndent);

                            parent.InsertBefore(familleBulletParagraph, habitationParagraph);
                        }

                        // Remove the original HABITATIONSECTION paragraph
                        parent.RemoveChild(habitationParagraph);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing HABITATION section: {ex.Message}");
            }
        }
        private void ReplaceIGHSection(Body body)
        {
            try
            {
                // Parse settings to get IGH information
                var settings = ParseSettingsFile();

                // Get IGH section data
                string ighText = "sans objet";
                var ighTypeTexts = new List<string>();

                // List of possible IGH type keys
                var possibleIghKeys = new List<string>
        {
            "GHATEXT", "GHOTEXT", "GHRTEXT", "GHSTEXT", "GHTCTEXT",
            "GHUTEXT", "GHW1TEXT", "GHW2TEXT", "GHZTEXT", "ITGHTEXT"
        };

                if (settings.ContainsKey("IGH"))
                {
                    // Get IGH text
                    if (settings["IGH"].ContainsKey("IGHTEXT") && !string.IsNullOrWhiteSpace(settings["IGH"]["IGHTEXT"]))
                        ighText = settings["IGH"]["IGHTEXT"];

                    // Get all IGH type texts
                    foreach (var key in possibleIghKeys)
                    {
                        if (settings["IGH"].ContainsKey(key) && !string.IsNullOrWhiteSpace(settings["IGH"][key]))
                        {
                            string typeValue = settings["IGH"][key];
                            ighTypeTexts.Add(typeValue);
                        }
                    }
                }

                // If no IGH type texts found, add a default
                if (ighTypeTexts.Count == 0)
                {
                    ighTypeTexts.Add(" ");
                }

                // Find all paragraphs that contain IGHSECTION
                var paragraphs = body.Descendants<Paragraph>().Where(p => p.InnerText.Contains("IGHSECTION")).ToList();

                foreach (var ighParagraph in paragraphs)
                {
                    // Get the parent of the current paragraph (could be body, table cell, etc.)
                    OpenXmlElement parent = ighParagraph.Parent;

                    if (parent != null)
                    {
                        // Create common run properties for Arial font and size 10
                        RunProperties commonRunProperties = new RunProperties(
                            new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                            new FontSize() { Val = "20" } // 20 half-points = 10 points
                        );

                        // Create the title paragraph with underline
                        var titleRun = new Run();
                        titleRun.RunProperties = new RunProperties(
                            new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                            new FontSize() { Val = "20" },
                            new Underline() { Val = UnderlineValues.Single }
                        );
                        titleRun.Append(new Text("Immeuble de Grande Hauteur:"));

                        var titleParagraph = new Paragraph(titleRun);

                        // Create bullet point for IGH text with proper indentation
                        var ighBulletRun = new Run(commonRunProperties.Clone() as RunProperties, new Text($"-   {ighText}"));
                        var ighBulletParagraph = new Paragraph(ighBulletRun);

                        // Add indentation to bullet point (720 twips = 0.5 inch)
                        var ighIndent = new ParagraphProperties(
                            new Indentation() { Left = "720" } // 0.5 inch indentation
                        );
                        ighBulletParagraph.PrependChild(ighIndent);

                        // Insert the title and main IGH text
                        parent.InsertBefore(titleParagraph, ighParagraph);
                        parent.InsertBefore(ighBulletParagraph, ighParagraph);

                        // Create bullet points for all IGH type texts
                        foreach (var typeText in ighTypeTexts)
                        {
                            var typeBulletRun = new Run(commonRunProperties.Clone() as RunProperties, new Text($"-   {typeText}"));
                            var typeBulletParagraph = new Paragraph(typeBulletRun);

                            // Add indentation to bullet point (720 twips = 0.5 inch)
                            var typeIndent = new ParagraphProperties(
                                new Indentation() { Left = "720" } // 0.5 inch indentation
                            );
                            typeBulletParagraph.PrependChild(typeIndent);

                            parent.InsertBefore(typeBulletParagraph, ighParagraph);
                        }

                        // Remove the original IGHSECTION paragraph
                        parent.RemoveChild(ighParagraph);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing IGH section: {ex.Message}");
            }
        }
        private void ZoneType_Checked(object sender, RoutedEventArgs e)
        {
            SaveCheckedSelections();
            SaveFormDataToFile();
        }
        private void NumericTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            // Optional: filter non-numeric input
            var textBox = sender as TextBox;
            if (textBox != null && !string.IsNullOrEmpty(textBox.Text))
            {
                if (!int.TryParse(textBox.Text, out _))
                {
                    // Remove invalid characters
                    textBox.Text = new string(textBox.Text.Where(char.IsDigit).ToArray());
                    textBox.CaretIndex = textBox.Text.Length; // keep cursor at end
                }
            }

            // Save updated form data
            SaveFormDataToFile();
        }


        private void SaveCheckedSelections()
        {
            // Find which SSI is checked
            string checkedSSI = new[] { SSI_A, SSI_B, SSI_C, SSI_D, SSI_E }
                .FirstOrDefault(r => r.IsChecked == true)?.Content.ToString() ?? "None";

            // Find which ZoneType is checked
            string checkedZoneType = new[] { ZoneType_1, ZoneType_2, ZoneType_5, ZoneType_3, ZoneType_4 }
                .FirstOrDefault(r => r.IsChecked == true)?.Content.ToString() ?? "None";

            // Prepare text
            string text = $"Checked SSI: {checkedSSI}\nChecked ZoneType: {checkedZoneType}";

            // Save into file (in the app folder)
            File.WriteAllText("CHECKED.txt", text);

        }
        private void ReplaceERPSection(Body body)
        {
            try
            {
                // Parse settings to get ERP information
                var settings = ParseSettingsFile();

                // Get the selected type from SelectedCheckbox.txt
                string selectedType = GetSelectedTypeFromCheckboxFile();

                // Get ERP section data
                string erpText = "sans objet";
                string typeText = " ";

                if (settings.ContainsKey("ERP"))
                {
                    if (settings["ERP"].ContainsKey("ERPTEXT") && !string.IsNullOrWhiteSpace(settings["ERP"]["ERPTEXT"]))
                        erpText = settings["ERP"]["ERPTEXT"];

                    // Get the type text based on the selected type from checkbox file
                    if (!string.IsNullOrEmpty(selectedType) &&
                        settings["ERP"].ContainsKey($"{selectedType}TEXT") &&
                        !string.IsNullOrWhiteSpace(settings["ERP"][$"{selectedType}TEXT"]))
                    {
                        typeText = settings["ERP"][$"{selectedType}TEXT"];
                    }
                }

                // Find all paragraphs that contain ERPSECTION
                var paragraphs = body.Descendants<Paragraph>().Where(p => p.InnerText.Contains("ERPSECTION")).ToList();

                foreach (var erpParagraph in paragraphs)
                {
                    // Get the parent of the current paragraph (could be body, table cell, etc.)
                    OpenXmlElement parent = erpParagraph.Parent;

                    if (parent != null)
                    {
                        // Create common run properties for Arial font and size 10
                        RunProperties commonRunProperties = new RunProperties(
                            new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                            new FontSize() { Val = "20" } // 20 half-points = 10 points
                        );

                        // Create the title paragraph with underline
                        var titleRun = new Run();
                        titleRun.RunProperties = new RunProperties(
                            new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" },
                            new FontSize() { Val = "20" },
                            new Underline() { Val = UnderlineValues.Single }
                        );
                        titleRun.Append(new Text("Établissement Recevant du Public:"));

                        var titleParagraph = new Paragraph(titleRun);

                        // Create bullet points with proper indentation
                        var bullet1Run = new Run(commonRunProperties.Clone() as RunProperties, new Text($"-   {erpText}"));
                        var bullet2Run = new Run(commonRunProperties.Clone() as RunProperties, new Text($"-   {typeText}"));

                        var bullet1Paragraph = new Paragraph(bullet1Run);
                        var bullet2Paragraph = new Paragraph(bullet2Run);

                        // Add indentation to bullet points (720 twips = 0.5 inch)
                        var indent1 = new ParagraphProperties(
                            new Indentation() { Left = "720" } // 0.5 inch indentation
                        );
                        var indent2 = new ParagraphProperties(
                            new Indentation() { Left = "720" } // 0.5 inch indentation
                        );

                        bullet1Paragraph.PrependChild(indent1);
                        bullet2Paragraph.PrependChild(indent2);

                        // Insert the new content before removing the old one
                        parent.InsertBefore(titleParagraph, erpParagraph);
                        parent.InsertBefore(bullet1Paragraph, erpParagraph);
                        parent.InsertBefore(bullet2Paragraph, erpParagraph);

                        // Remove the original ERPSECTION paragraph
                        parent.RemoveChild(erpParagraph);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing ERP section: {ex.Message}");
            }
        }

        private string GetSelectedTypeFromCheckboxFile()
        {
            string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "SelectedCheckbox.txt");

            if (!File.Exists(filePath))
                return null;

            try
            {
                var lines = File.ReadAllLines(filePath);

                foreach (string line in lines)
                {
                    string trimmedLine = line.Trim();

                    // Look for the "Selected Type:" pattern
                    if (trimmedLine.StartsWith("Selected Type:", StringComparison.OrdinalIgnoreCase))
                    {
                        string typeKey = trimmedLine.Replace("Selected Type:", "").Trim();
                        return typeKey;
                    }
                }

                return null; // No selected type found
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error reading SelectedCheckbox.txt: {ex.Message}");
                return null;
            }
        }

        private void AddBulletPoint(Body body, Paragraph previousParagraph, string text)
        {
            var bulletParagraph = new Paragraph();

            // Create bullet point run
            var run = new Run();
            var textElement = new Text($"-   {text}");
            run.Append(textElement);

            bulletParagraph.Append(run);

            // Insert after the previous paragraph
            body.InsertAfter(bulletParagraph, previousParagraph);
        }


        private void ReplaceTextInAllHeaders(WordprocessingDocument doc, string searchText, string replacementText)
        {
            foreach (var headerPart in doc.MainDocumentPart.HeaderParts)
            {
                var header = headerPart.Header;
                bool changed = false;

                foreach (var textElement in header.Descendants<Text>())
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
        private void ReplaceTextInEntireDocument2(WordprocessingDocument doc, string searchText, string replacementText)
        {
            // Replace in main document body
            var body = doc.MainDocumentPart.Document.Body;
            bool bodyChanged = ReplaceTextWithNewlines(body, searchText, replacementText);

            if (bodyChanged)
            {
                doc.MainDocumentPart.Document.Save();
            }

            // Replace in headers
            foreach (var headerPart in doc.MainDocumentPart.HeaderParts)
            {
                var header = headerPart.Header;
                bool headerChanged = ReplaceTextWithNewlines(header, searchText, replacementText);

                if (headerChanged)
                {
                    headerPart.Header.Save();
                }
            }

            // Replace in footers
            foreach (var footerPart in doc.MainDocumentPart.FooterParts)
            {
                var footer = footerPart.Footer;
                bool footerChanged = ReplaceTextWithNewlines(footer, searchText, replacementText);

                if (footerChanged)
                {
                    footerPart.Footer.Save();
                }
            }
        }

        private bool ReplaceTextWithNewlines(OpenXmlElement element, string searchText, string replacementText)
        {
            bool changed = false;

            // Split the replacement text by newlines
            string[] lines = replacementText.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.None);

            // Find all text elements that contain the search text
            var texts = element.Descendants<Text>().Where(t => t.Text.Contains(searchText)).ToList();

            foreach (var text in texts)
            {
                if (text.Text.Contains(searchText))
                {
                    changed = true;

                    // Get the parent paragraph to maintain formatting
                    var paragraph = text.Ancestors<Paragraph>().FirstOrDefault();

                    if (paragraph != null && lines.Length > 1)
                    {
                        // Multiple lines - replace with multiple paragraphs
                        ReplaceWithMultipleParagraphs(paragraph, text, searchText, lines);
                    }
                    else
                    {
                        // Single line - simple replacement
                        text.Text = text.Text.Replace(searchText, replacementText);
                    }
                }
            }

            return changed;
        }

        private void ReplaceWithMultipleParagraphs(Paragraph originalParagraph, Text originalText, string searchText, string[] lines)
        {
            // Remove the original text node
            originalText.Remove();

            // Get the parent of the paragraph (body, header, footer, etc.)
            var parent = originalParagraph.Parent;

            Paragraph firstNewParagraph = null;
            Paragraph lastNewParagraph = null;

            // Create new paragraphs for each line
            for (int i = 0; i < lines.Length; i++)
            {
                Paragraph newParagraph = (Paragraph)originalParagraph.Clone();

                // Clear existing text and add our new text
                var runs = newParagraph.Descendants<Run>().ToList();
                if (runs.Count > 0)
                {
                    // Clear all text elements in the first run
                    var textElements = runs[0].Descendants<Text>().ToList();
                    foreach (var te in textElements)
                    {
                        te.Remove();
                    }

                    // Add the new text
                    runs[0].AppendChild(new Text(lines[i]));
                }
                else
                {
                    // If no runs exist, create one
                    newParagraph.AppendChild(new Run(new Text(lines[i])));
                }

                // Set paragraph properties for 0.64 cm left indent
                var paragraphProperties = newParagraph.Elements<ParagraphProperties>().FirstOrDefault();
                if (paragraphProperties == null)
                {
                    paragraphProperties = new ParagraphProperties();
                    newParagraph.InsertAt(paragraphProperties, 0);
                }

                var indent = paragraphProperties.Elements<Indentation>().FirstOrDefault();
                if (indent == null)
                {
                    indent = new Indentation();
                    paragraphProperties.Append(indent);
                }

                // 0.64 cm = 360 twips (1 cm = 567 twips)
                indent.Left = "360";

                // Insert the paragraphs in order
                if (i == 0)
                {
                    parent.InsertAfter(newParagraph, originalParagraph);
                    firstNewParagraph = newParagraph;
                }
                else
                {
                    parent.InsertAfter(newParagraph, lastNewParagraph);
                }

                lastNewParagraph = newParagraph;
            }

            // Remove the original empty paragraph
            originalParagraph.Remove();
        }




        private bool ReplaceTextInElement(OpenXmlElement element, string searchText, string replacementText)
        {
            bool changed = false;

            foreach (var textElement in element.Descendants<Text>())
            {
                if (textElement.Text.Contains(searchText))
                {
                    textElement.Text = textElement.Text.Replace(searchText, replacementText);
                    changed = true;
                }
            }

            return changed;
        }
        private void ReplaceTextInAllFooters(WordprocessingDocument doc, string searchText, string replacementText)
        {
            foreach (var footerPart in doc.MainDocumentPart.FooterParts)
            {
                var footer = footerPart.Footer;
                bool changed = false;

                foreach (var textElement in footer.Descendants<Text>())
                {
                    if (textElement.Text.Contains(searchText))
                    {
                        textElement.Text = textElement.Text.Replace(searchText, replacementText);
                        changed = true;
                    }
                }

                if (changed)
                {
                    footer.Save();
                }
            }
        }


       
        private string Normalize(string input)
        {
            if (input == null) return "";

            string normalized = input.ToLowerInvariant()
                .Replace("«", "\"").Replace("»", "\"")
                .Replace("’", "'").Replace("‘", "'")
                .Replace("“", "\"").Replace("”", "\"")
                .Replace("\n", " ").Replace("\r", " ")
                .Replace("  ", " "); // collapse double spaces

            // Remove diacritics
            var sb = new StringBuilder();
            foreach (char c in normalized.Normalize(NormalizationForm.FormD))
            {
                var uc = System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c);
                if (uc != System.Globalization.UnicodeCategory.NonSpacingMark)
                {
                    sb.Append(c);
                }
            }

            return sb.ToString().Normalize(NormalizationForm.FormC);
        }
        private void OpenGeneratedDocument()
        {
            try
            {
                Mouse.OverrideCursor = Cursors.Wait;

                // First try to find a document created in the current minute
                _lastGeneratedDocumentPath = FindCurrentMinuteDocument();

                // If no document found for current minute or it doesn't exist, create a new one
                if (string.IsNullOrEmpty(_lastGeneratedDocumentPath) || !File.Exists(_lastGeneratedDocumentPath))
                {
                    // Create a new document by calling the Create_Click method
                    Create_Click(null, null);

                    // Check if the document was created successfully
                    if (string.IsNullOrEmpty(_lastGeneratedDocumentPath) || !File.Exists(_lastGeneratedDocumentPath))
                    {
                        MessageBox.Show("Le document n'a pas pu être généré.", "Erreur",
                                      MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }
                }

                // Open the document
                try
                {
                    Process.Start(new ProcessStartInfo(_lastGeneratedDocumentPath)
                    {
                        UseShellExecute = true
                    });
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Impossible d'ouvrir le document: {ex.Message}", "Erreur",
                                  MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur lors de l'ouverture du document: {ex.Message}", "Erreur",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }
        }

        private string FindCurrentMinuteDocument()
        {
            try
            {
                string affairsPath = ProjectPathHelper.GetProjectAffairsPath();
                if (string.IsNullOrWhiteSpace(affairsPath))
                    return null;
                string targetDirectory = ProjectPathHelper.GetCCFDocumentsFolder(affairsPath);
                if (string.IsNullOrWhiteSpace(targetDirectory) || !Directory.Exists(targetDirectory))
                    return null;

                // Get all docx files and find ones created in the current minute
                var files = Directory.GetFiles(targetDirectory, "*.docx");
                if (files.Length == 0)
                    return null;

                // Get current time rounded to the minute (remove seconds and milliseconds)
                DateTime currentMinute = DateTime.Now.AddSeconds(-DateTime.Now.Second)
                                                   .AddMilliseconds(-DateTime.Now.Millisecond);

                // Find files created in the current minute
                var currentMinuteFiles = files
                    .Select(f => new FileInfo(f))
                    .Where(fi => fi.CreationTime >= currentMinute &&
                                 fi.CreationTime < currentMinute.AddMinutes(1))
                    .OrderByDescending(fi => fi.CreationTime)
                    .ToList();

                return currentMinuteFiles.FirstOrDefault()?.FullName;
            }
            catch
            {
                return null;
            }
        }
        private bool ValidateFields(out List<string> missingFields)
        {
            missingFields = new List<string>();
            if (!_isDataLoaded || _isLoading)
                return true;
            // --- Default Texts for TextBoxes ---
            var defaultTextBox1 = originalText1;
            var defaultTextBox2 = originalText2;
            var defaultTextBox3 = originalText3;
            var defaultTextBox4 = originalText4;
            var defaultTextBox5 = originalText;

            

            if (string.IsNullOrWhiteSpace(TextBox1.Text) || TextBox1.Text.Trim() == defaultTextBox1.Trim())
                missingFields.Add("Fonctionnement local (4.3.2)");

            if (string.IsNullOrWhiteSpace(TextBox2.Text) || TextBox2.Text.Trim() == defaultTextBox2.Trim())
                missingFields.Add("Surveillance centralisée (4.3.1)");

            if (string.IsNullOrWhiteSpace(TextBox3.Text) || TextBox3.Text.Trim() == defaultTextBox3.Trim())
                missingFields.Add("Programme de travail (2.2)");

            if (string.IsNullOrWhiteSpace(TextBox4.Text) || TextBox4.Text.Trim() == defaultTextBox4.Trim())
                missingFields.Add("Présentation établissement (2.1)");
            if (string.IsNullOrWhiteSpace(newTextBox.Text))
                missingFields.Add("Fonctionnement à distance(4.3.3)");
            if (string.IsNullOrWhiteSpace(TextBox5.Text) || TextBox5.Text.Trim() == originalText)
                missingFields.Add("Documents communiqués (1)");

            // --- Numeric Fields Validation ---
            if (string.IsNullOrWhiteSpace(NumericTextBox1.Text) )
                missingFields.Add("Zones de détection (5.2)");

            if (string.IsNullOrWhiteSpace(NumericTextBox2.Text))
                missingFields.Add("Zones manuelles (5.2)");

            if (string.IsNullOrWhiteSpace(NumericTextBox3.Text))
                missingFields.Add("Zones d'alarme (5.2)");

            if (string.IsNullOrWhiteSpace(NumericTextBox4.Text))
                missingFields.Add("Zones compartimentage (5.2)");

            if (string.IsNullOrWhiteSpace(NumericTextBox5.Text))
                missingFields.Add("Zones fumées (5.2)");

            //// --- Checkbox Validation ---
            //if (CheckBox_6_1_3.IsChecked != true)
            //    missingFields.Add("Indicateur d'action extérieure (6.1.3)");

            //if (CheckBox_6_1_5.IsChecked != true)
            //    missingFields.Add("Tableaux Répétiteurs (6.1.5)");

            //if (CheckBox_6_2_1_3.IsChecked != true)
            //    missingFields.Add("Diffuseurs d'alarme (6.2.1.13)");

            //if (CheckBox_6_2_1_14.IsChecked != true)
            //    missingFields.Add("Diffuseurs visuels d’alarme incendie (6.2.1.14)");

            //if (CheckBox_6_2_1_15.IsChecked != true)
            //    missingFields.Add("Gestion des sorties de secours (6.2.1.15)");

            //if (CheckBox_6_2_1_16.IsChecked != true)
            //    missingFields.Add("Éclairage de sécurité (6.2.1.16)");

            //if (CheckBox_6_2_1_17.IsChecked != true)
            //    missingFields.Add("Arrêt technique lié à la fonction d’évacuation (6.2.1.17)");

            //if (CheckBox_6_2_1_18.IsChecked != true)
            //    missingFields.Add("Scénarios (6.2.1.18)");

            //if (CheckBox_6_2_1_19.IsChecked != true)
            //    missingFields.Add("Portes à fermeture automatique (6.2.1.19)");

            //if (CheckBox_6_2_1_20.IsChecked != true)
            //    missingFields.Add("Clapets coupe-feu (6.2.1.20)");

            //if (CheckBox_6_2_1_21.IsChecked != true)
            //    missingFields.Add("Réarmement du DAS (6.2.1.21)");

            //if (CheckBox_6_2_1_22.IsChecked != true)
            //    missingFields.Add("Non-arrêt des cabines d'ascenseur (6.2.1.22)");

            //if (CheckBox_6_2_1_23.IsChecked != true)
            //    missingFields.Add("Arrêt technique lié à la fonction de compartimentage (6.2.1.23)");

            //if (CheckBox_6_2_1_25.IsChecked != true)
            //    missingFields.Add("Volets et ouvrants de désenfumage (6.2.1.25)");

            //if (CheckBox_6_2_1_26.IsChecked != true)
            //    missingFields.Add("Dispositif d’évacuation naturelle de fumées et de chaleur (DENFC) (6.2.1.26)");

            //if (CheckBox_6_2_1_29.IsChecked != true)
            //    missingFields.Add("Ventilateurs et coffrets de relayage (6.2.1.29)");

            //if (CheckBox_6_2_1_30.IsChecked != true)
            //    missingFields.Add("Arrêt des ventilateurs (arrêt pompier) (6.2.1.30)");

            return missingFields.Count == 0;
        }

        // Helper method to detect default text (placeholder)
        private bool IsDefaultText(TextBox textBox)
        {
            return textBox.Foreground is SolidColorBrush brush &&
                   brush.Color == Colors.Black &&
                   brush.Opacity == 0.5;
        }
        private void ResetFieldVisuals()
        {
            // Reset textboxes
            var defaultBorderBrush = new SolidColorBrush(System.Windows.Media.Color.FromRgb(225, 232, 237)); // #E1E8ED
            TextBox1.BorderBrush = defaultBorderBrush;
            TextBox2.BorderBrush = defaultBorderBrush;
            TextBox3.BorderBrush = defaultBorderBrush;
            TextBox4.BorderBrush = defaultBorderBrush;
            TextBox5.BorderBrush = defaultBorderBrush;

            // Reset numeric fields
            NumericTextBox1.BorderBrush = defaultBorderBrush;
            NumericTextBox2.BorderBrush = defaultBorderBrush;
            NumericTextBox3.BorderBrush = defaultBorderBrush;
            NumericTextBox4.BorderBrush = defaultBorderBrush;
            NumericTextBox5.BorderBrush = defaultBorderBrush;

            // Reset checkboxes
            var defaultForeground = new SolidColorBrush(System.Windows.Media.Color.FromRgb(51, 51, 51)); // #333333
            CheckBox_6_1_3.Foreground = defaultForeground;
            CheckBox_6_1_5.Foreground = defaultForeground;
            CheckBox_6_2_1_3.Foreground = defaultForeground;
            CheckBox_6_2_1_14.Foreground = defaultForeground;
            CheckBox_6_2_1_15.Foreground = defaultForeground;
            CheckBox_6_2_1_16.Foreground = defaultForeground;
            CheckBox_6_2_1_17.Foreground = defaultForeground;
            CheckBox_6_2_1_18.Foreground = defaultForeground;
            CheckBox_6_2_1_19.Foreground = defaultForeground;
            CheckBox_6_2_1_20.Foreground = defaultForeground;
            CheckBox_6_2_1_21.Foreground = defaultForeground;
            CheckBox_6_2_1_22.Foreground = defaultForeground;
            CheckBox_6_2_1_23.Foreground = defaultForeground;
            CheckBox_6_2_1_25.Foreground = defaultForeground;
            CheckBox_6_2_1_26.Foreground = defaultForeground;
            CheckBox_6_2_1_29.Foreground = defaultForeground;
            CheckBox_6_2_1_30.Foreground = defaultForeground;
        }
        private bool ShowValidationDialog(List<string> missingFields)
        {
            if (missingFields == null || missingFields.Count == 0)
                return true; // Allow to proceed

            var messageBuilder = new StringBuilder();
            messageBuilder.AppendLine("Les champs suivants n'ont pas été complétés ou contiennent des valeurs par défaut:");
            messageBuilder.AppendLine();

            foreach (var field in missingFields)
            {
                messageBuilder.AppendLine($"• {field}");
            }

            messageBuilder.AppendLine();
            messageBuilder.Append("Souhaitez-vous continuer sans compléter ces éléments?");

            var result = MessageBox.Show(
                messageBuilder.ToString(),
                "Validation requise",
                MessageBoxButton.YesNo,
                MessageBoxImage.Warning
            );

            return result == MessageBoxResult.Yes; // Only return true if user accepts
        }

        private void CreateDocument(object sender, RoutedEventArgs e)
        {
            if (!ValidateFields(out List<string> missingFields))
            {
                bool userWantsToProceed = ShowValidationDialog(missingFields);
                if (!userWantsToProceed)
                    return; // Stop only if user clicked "No"
            }

            try
            {
                Mouse.OverrideCursor = Cursors.Wait;

                string appDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string templatePath = Path.Combine(appDirectory, "Document", "CCF Explicatif.docx");

                // Parse project details first to get required information
                var details = ParseProjectDetails();

                if (!details.TryGetValue("Project Name", out string projectName))
                {
                    MessageBox.Show("Project Name not found in details file.", "Error",
                                  MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                if (!details.TryGetValue("ProjectCity", out string city))
                {
                    MessageBox.Show("Project City not found in details file.", "Error",
                                  MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                if (!details.TryGetValue("FileNumber", out string filenumber))
                {
                    MessageBox.Show("File number not found in details file.", "Error",
                                  MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                if (!details.TryGetValue("ManagerCompany", out string managercompany))
                {
                    MessageBox.Show("ManagerCompany not found in details file.", "Error",
                                  MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                if (!details.TryGetValue("Work", out string work))
                {
                    MessageBox.Show("Work not found in details file.", "Error",
                                  MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                // Get the selected index from combobox
                string indexValue = "A"; // Default value
                if (_indexComboBox.SelectedItem is ComboBoxItem selectedItem)
                {
                    string content = selectedItem.Content?.ToString() ?? "Indice A";
                    indexValue = content.Contains("Indice") ? content.Replace("Indice", "").Trim() : content;
                }

                // Use project path from database (Affairs folder)
                string affairsPathDoc = ProjectPathHelper.GetProjectAffairsPath();
                if (string.IsNullOrWhiteSpace(affairsPathDoc))
                {
                    MessageBox.Show("Aucun chemin de projet (Affaires) enregistré. Créez d'abord le dossier projet via Paramètres > Répertoire (Modèle).",
                        "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
                string targetDirectoryDoc = ProjectPathHelper.GetCCFDocumentsFolder(affairsPathDoc);
                if (string.IsNullOrWhiteSpace(targetDirectoryDoc))
                {
                    MessageBox.Show("Impossible de déterminer le dossier CCF.", "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                // Ensure the target directory exists
                Directory.CreateDirectory(targetDirectoryDoc);

                // Get the next sequential number
                int nextNumberDoc = GetNextSequentialNumber(targetDirectoryDoc, projectName, city);
                string numberPrefix = nextNumberDoc.ToString("D2"); // Format as 01, 02, 03, etc.

                // Create the new file name with the required format
                string creationDate = DateTime.Now.ToString("yyyyMMdd");
                string newFileName = $"{numberPrefix}-CCF SSI-{projectName}-{city}-{creationDate}-IND {indexValue}.docx";
                string newFilePath = Path.Combine(targetDirectoryDoc, newFileName);
                _lastGeneratedDocumentPath = newFilePath;

                if (!File.Exists(templatePath))
                {
                    MessageBox.Show("Template document not found", "Error",
                                  MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                // Copy the template to the new location (no overwrite needed since we're creating new)
                File.Copy(templatePath, newFilePath);

                // Open the document with proper settings
                using (WordprocessingDocument doc = WordprocessingDocument.Open(newFilePath, true))
                {
                    // Ensure we have access to the main document part
                    if (doc.MainDocumentPart == null)
                    {
                        MessageBox.Show("The document is corrupted - MainDocumentPart is missing", "Error",
                                      MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }

                    // Get the document body with null checks
                    Body body = doc.MainDocumentPart.Document.Body;
                    if (body == null)
                    {
                        MessageBox.Show("The document is corrupted - Body is missing", "Error",
                                      MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }

                    HandleExternalActionIndicatorSection(body);
                    ReplaceExactMatchesEnhanced(doc);
                    HandleDAGSIndicatorSection(body);
                    HandleTREIndicatorSection(body);
                    HandleDVAFIndicatorSection(body);
                    HandleEmergencyExitsSection(body);
                    HandleEmergencyLightingSection(body);
                    HandleTechnicalStopSection(body);
                    HandleSmokeControlSection(body);
                    HandleSmokeExhaustSection(body);
                    HandleVentilatorsSection(body);
                    HandleFanStopControlSection(body);
                    HandleScenariosSection(body);
                    HandleAutoDoorsSection(body);
                    HandleTechnicalShutdownSection(body);
                    HandleDasRearmSection(body);
                    HandleFireDamperSection(body);
                    HandleElevatorNonStopSection(body);
                    ReplaceProjectInformation(body);
                    ReplaceHeaderAndFooter(doc);
                    ReplaceTextInAllHeaders(doc, "Yoohoooo", projectName);
                    ReplaceTextInAllHeaders(doc, "00000000", filenumber);
                    ReplaceTextInAllHeaders(doc, "Work", work);
                    ReplaceTextInAllFooters(doc, "Work", work);
                    // First, read the SelectedCheckbox.txt to determine which sections are available
                    string[] selectedSections = GetSelectedSectionsFromCheckboxFile();

                    // Call replace functions only for available sections
                    foreach (string section in selectedSections)
                    {
                        switch (section.ToUpper())
                        {
                            case "ERP":
                                ReplaceERPSection(body);
                                break;
                            case "ERT":
                                ReplaceERTSection(body);
                                break;
                            case "IGH":
                                ReplaceIGHSection(body);
                                break;
                            case "ICPE":
                                ReplaceICPESection(body);
                                break;
                            case "HABITATION":
                                ReplaceHABITATIONSection(body);
                                break;
                        }
                    }

                    // Replace sections that are NOT available with empty spaces
                    string[] allSections = { "ERP", "ERT", "IGH", "ICPE", "HABITATION" };
                    foreach (string section in allSections)
                    {
                        if (!selectedSections.Contains(section, StringComparer.OrdinalIgnoreCase))
                        {
                            string sectionPlaceholder = $"{section.ToUpper()}SECTION";
                            ReplaceTextInEntireDocument(doc, sectionPlaceholder, " ");
                        }
                    }
                    ReplaceCategorySection(body);
                    if (TextBox5.Text == originalText)
                    {
                        ReplaceTextInEntireDocument2(doc, "Singlehimarega", "sans objet");
                    }
                    else
                    {
                        ReplaceTextInEntireDocument2(doc, "Singlehimarega", TextBox5.Text);
                    }
                    if (TextBox4.Text == originalText4) { ReplaceTextInEntireDocument(doc, "Nahimainahimarunga", "sans objet"); }
                    else { ReplaceTextInEntireDocument(doc, "Nahimainahimarunga", TextBox4.Text); }
                    if (TextBox3.Text == originalText3) { ReplaceTextInEntireDocument(doc, "HanTuMarega", "sans objet"); }
                    else { ReplaceTextInEntireDocument(doc, "HanTuMarega", TextBox3.Text); }
                    if (TextBox2.Text == originalText2) { ReplaceTextInEntireDocument(doc, "BilkulMarega", "sans objet"); }
                    else { ReplaceTextInEntireDocument(doc, "BilkulMarega", TextBox2.Text); }
                    // Call this method when you want to process the compartment text
                    ReplaceCompartmentText(doc);
                    ReplaceDessenText(doc);

                    ReplaceSSICategoryAndZoneType(body);
                    ReplaceEquipmentList(body);
                    //ReplaceNotApplicable(body);
                    ReplaceZoneDefinitions(body);
                    ReplaceWantWithTypeTextBlocks(body);
                    ReplaceLoveWithCategoryTextBlock(body);
                    ReplaceNow12WithSansObjetContent(body);

                    // Explicitly save the document part
                    doc.MainDocumentPart.Document.Save();
                }

                _lastGeneratedDocumentPath = newFilePath;

                MessageBox.Show($"Document successfully created:\n{newFilePath}", "Success",
                              MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error creating document: {ex.Message}\n\nStack Trace:\n{ex.StackTrace}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }
        }
        private void ReplaceCompartmentText(WordprocessingDocument doc)
        {
            string searchText = "YehFunctionhai";
            string replacementText;

            // Check the checkbox state
            if (MainCompartmentCheckBox.IsChecked == true)
            {
                // Checkbox is checked - keep original text
                replacementText = "Fonction COMPARTIMENTAGE";
            }
            else
            {
                // Checkbox is not checked - append "(Sans Objet)"
                replacementText = "Fonction COMPARTIMENTAGE (Sans Objet)";
            }

            // Replace in main document body
            var body = doc.MainDocumentPart.Document.Body;
            bool bodyChanged = ReplaceTextWithNewlines(body, searchText, replacementText);

            if (bodyChanged)
            {
                doc.MainDocumentPart.Document.Save();
            }

            // Replace in headers
            foreach (var headerPart in doc.MainDocumentPart.HeaderParts)
            {
                var header = headerPart.Header;
                bool headerChanged = ReplaceTextWithNewlines(header, searchText, replacementText);

                if (headerChanged)
                {
                    headerPart.Header.Save();
                }
            }

            // Replace in footers
            foreach (var footerPart in doc.MainDocumentPart.FooterParts)
            {
                var footer = footerPart.Footer;
                bool footerChanged = ReplaceTextWithNewlines(footer, searchText, replacementText);

                if (footerChanged)
                {
                    footerPart.Footer.Save();
                }
            }
        }
        private void ReplaceDessenText(WordprocessingDocument doc)
        {
            string searchText = "YehFunction2hai";
            string replacementText;

            // Check the checkbox state
            if (MainCompartmentCheckBox.IsChecked == true)
            {
                // Checkbox is checked - keep original text
                replacementText = "Fonction DESENFUMAGE";
            }
            else
            {
                // Checkbox is not checked - append "(Sans Objet)"
                replacementText = "Fonction DESENFUMAGE (Sans Objet)";
            }

            // Replace in main document body
            var body = doc.MainDocumentPart.Document.Body;
            bool bodyChanged = ReplaceTextWithNewlines(body, searchText, replacementText);

            if (bodyChanged)
            {
                doc.MainDocumentPart.Document.Save();
            }

            // Replace in headers
            foreach (var headerPart in doc.MainDocumentPart.HeaderParts)
            {
                var header = headerPart.Header;
                bool headerChanged = ReplaceTextWithNewlines(header, searchText, replacementText);

                if (headerChanged)
                {
                    headerPart.Header.Save();
                }
            }

            // Replace in footers
            foreach (var footerPart in doc.MainDocumentPart.FooterParts)
            {
                var footer = footerPart.Footer;
                bool footerChanged = ReplaceTextWithNewlines(footer, searchText, replacementText);

                if (footerChanged)
                {
                    footerPart.Footer.Save();
                }
            }
        }
        private void ReplaceExactMatchesEnhanced(WordprocessingDocument doc)
        {
            var details = ParseProjectDetails();

            // Validate all required fields at once
            var requiredFields = new[] {
        "ManagerCompany", "ManagerLastName", "ManagerFirstName", "ControllerFirstName",
        "ControllerLastName", "ManagerPhone", "ManagerEmail", "ManagerAddress",
        "ControllerAddress", "ControllerEmail", "ControllerPhone", "ControllerCompany",
        "Work", "OwnerName", "OwnerAddress", "OwnerCity", "OwnerPostalCode", "OwnerEmail", "OwnerPhone"
    };

            foreach (var field in requiredFields)
            {
                if (!details.ContainsKey(field))
                {
                    MessageBox.Show($"{field} not found in details file.", "Error",
                                   MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
            }

            var replacements = new Dictionary<string, string>
    {
        {"ManagerName", details["ManagerCompany"]},
        {"ManagerMobile", details["ManagerPhone"]},
        {"ManagerEmail", details["ManagerEmail"]},
        {"ManagerAddress", details["ManagerAddress"]},
        {"Work", details["Work"]},
        {"ControllerName", details["ControllerCompany"]},
        {"ConMobile", details["ControllerPhone"]},
        {"ConEmail", details["ControllerEmail"]},
        {"ControllerAddress", details["ControllerAddress"]},
        {"ProjectOwner", details["OwnerName"]},
        {"owneraddress", details["OwnerAddress"]},
        {"ownerpostal", details["OwnerPostalCode"]},
        {"ownercity", details["OwnerCity"]},
        {"ownerphone", details["OwnerPhone"]},
        {"owneremail", details["OwnerEmail"]}
    };

            var body = doc.MainDocumentPart.Document.Body;
            var paragraphs = body.Descendants<Paragraph>();

            foreach (var paragraph in paragraphs)
            {
                var texts = paragraph.Descendants<Text>().ToList();
                string fullText = string.Join("", texts.Select(t => t.Text));
                string originalText = fullText;

                // Replace ALL placeholders in this paragraph
                foreach (var replacement in replacements)
                {
                    fullText = fullText.Replace(replacement.Key, replacement.Value);
                }

                // Only update if changes were made
                if (fullText != originalText)
                {
                    // Clear the old texts
                    foreach (var t in texts)
                    {
                        t.Text = string.Empty;
                    }

                    // Insert the new replaced text into the first run
                    if (texts.Count > 0)
                    {
                        texts[0].Text = fullText;
                    }
                }
            }
        }

        private string GetParagraphText(Paragraph paragraph)
        {
            StringBuilder sb = new StringBuilder();
            foreach (var text in paragraph.Descendants<Text>())
            {
                sb.Append(text.Text);
            }
            return sb.ToString();
        }
        private void ReplaceProjectInformation(Body body)
        {
            try
            {
                var projectDetails = ParseProjectDetails();

                // Create replacement mappings
                var replacements = new Dictionary<string, string>
                {
                    // Project information
                    ["Name Project"] = projectDetails.GetValueOrDefault("Project Name"),
                    ["Adress"] = projectDetails.GetValueOrDefault("ProjectAddress"),
                    ["WorkMain"] = projectDetails.GetValueOrDefault("Work"),
                    ["Postal Code, City"] = $"{projectDetails.GetValueOrDefault("ProjectPostalCode")}, {projectDetails.GetValueOrDefault("ProjectCity")}",

                   
                };

                // Process all text elements first
                foreach (var text in body.Descendants<Text>())
                {
                    foreach (var replacement in replacements)
                    {
                        if (text.Text.Contains(replacement.Key) && !string.IsNullOrEmpty(replacement.Value))
                        {
                            text.Text = text.Text.Replace(replacement.Key, replacement.Value);
                        }
                    }
                }

               
                
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error replacing project information: {ex.Message}");
                MessageBox.Show($"Error replacing project information: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void ReplaceParagraphContent(Paragraph paragraph, string newContent)
        {
            // Remove all existing text elements
            var texts = paragraph.Descendants<Text>().ToList();
            foreach (var text in texts)
            {
                text.Remove();
            }

            // Get the first run or create one if none exists
            var firstRun = paragraph.Elements<Run>().FirstOrDefault();
            if (firstRun == null)
            {
                firstRun = new Run();
                paragraph.AppendChild(firstRun);
            }

            // Add new text content while preserving the run's formatting
            firstRun.AppendChild(new Text(newContent));

            // Remove any additional runs
            var extraRuns = paragraph.Elements<Run>().Skip(1).ToList();
            foreach (var run in extraRuns)
            {
                run.Remove();
            }
        }

        private void SaveCurrentFormData(string index)
        {
            var formData = new FormData
            {
                // Only save text if it's different from original (user has edited it)
                DocumentText = IsTextEdited(TextBox5, GetOriginalTextForTextBox(TextBox5)) ? (TextBox5?.Text ?? string.Empty) : string.Empty,
                WorkProgramText = IsTextEdited(TextBox3, GetOriginalTextForTextBox(TextBox3)) ? (TextBox3?.Text ?? string.Empty) : string.Empty,
                PresentationText = IsTextEdited(TextBox4, GetOriginalTextForTextBox(TextBox4)) ? (TextBox4?.Text ?? string.Empty) : string.Empty,
                RegulationText1 = IsTextEdited(TextBox2, GetOriginalTextForTextBox(TextBox2)) ? (TextBox2?.Text ?? string.Empty) : string.Empty,
                RegulationText2 = IsTextEdited(TextBox1, GetOriginalTextForTextBox(TextBox1)) ? (TextBox1?.Text ?? string.Empty) : string.Empty,

                NewTextBoxText = newTextBox?.Text ?? string.Empty,
                SecondaryActivity = SansObjetTextBox?.Text ?? string.Empty,
                HasSleepingRooms = LocauxSommeilCheckBox?.IsChecked ?? false,
                DateText = DateTextBox?.Text ?? string.Empty,

                // Radio button groups
                EstablishmentType = GetSelectedRadioButtonValue("EstablishmentType"),
                SSICategory = GetSelectedRadioButtonValue("SSICategory"),
                ZoneType = GetSelectedRadioButtonValue("ZoneType")
            };

            // Save all checkbox states
            formData.CheckboxStates.Add("CheckBox_6_1_3", CheckBox_6_1_3?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_1_5", CheckBox_6_1_5?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_3", CheckBox_6_2_1_3?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_14", CheckBox_6_2_1_14?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_15", CheckBox_6_2_1_15?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_16", CheckBox_6_2_1_16?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_17", CheckBox_6_2_1_17?.IsChecked ?? false);
            formData.CheckboxStates.Add("MainCompartmentCheckBox", MainCompartmentCheckBox?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_18", CheckBox_6_2_1_18?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_19", CheckBox_6_2_1_19?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_20", CheckBox_6_2_1_20?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_21", CheckBox_6_2_1_21?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_22", CheckBox_6_2_1_22?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_23", CheckBox_6_2_1_23?.IsChecked ?? false);
            formData.CheckboxStates.Add("MainDesenfumageCheckBox", MainDesenfumageCheckBox?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_25", CheckBox_6_2_1_25?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_26", CheckBox_6_2_1_26?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_29", CheckBox_6_2_1_29?.IsChecked ?? false);
            formData.CheckboxStates.Add("CheckBox_6_2_1_30", CheckBox_6_2_1_30?.IsChecked ?? false);
            formData.CheckboxStates.Add("SansObjetCheckBox", SansObjetCheckBox?.IsChecked ?? false);

            // Save checkbox text content
            formData.CheckboxTexts.Add("TextBox_6_2_1_18", TextBox_6_2_1_18?.Text ?? string.Empty);
            formData.CheckboxTexts.Add("TextBox_6_2_1_19", TextBox_6_2_1_19?.Text ?? string.Empty);
            formData.CheckboxTexts.Add("TextBox_6_2_1_20", TextBox_6_2_1_20?.Text ?? string.Empty);
            formData.CheckboxTexts.Add("TextBox_6_2_1_21", TextBox_6_2_1_21?.Text ?? string.Empty);
            formData.CheckboxTexts.Add("TextBox_6_2_1_22", TextBox_6_2_1_22?.Text ?? string.Empty);
            formData.CheckboxTexts.Add("TextBox_6_2_1_23", TextBox_6_2_1_23?.Text ?? string.Empty);
            formData.CheckboxTexts.Add("TextBox_6_2_1_25", TextBox_6_2_1_25?.Text ?? string.Empty);
            formData.CheckboxTexts.Add("TextBox_6_2_1_26", TextBox_6_2_1_26?.Text ?? string.Empty);
            formData.CheckboxTexts.Add("TextBox_6_2_1_29", TextBox_6_2_1_29?.Text ?? string.Empty);
            formData.CheckboxTexts.Add("TextBox_6_2_1_30", TextBox_6_2_1_30?.Text ?? string.Empty);

            // Save numeric values - only if they're different from defaults
            SaveNumericValue(formData.ZoneCounts, "ZDA", NumericTextBox1, " ");
            SaveNumericValue(formData.ZoneCounts, "ZDM", NumericTextBox2, " ");
            SaveNumericValue(formData.ZoneCounts, "ZA", NumericTextBox3, " ");
            SaveNumericValue(formData.ZoneCounts, "ZC", NumericTextBox4, " ");
            SaveNumericValue(formData.ZoneCounts, "ZF", NumericTextBox5, " ");

            FormDataManager.SaveData(index, formData);
        }
        private void SaveNumericValue(Dictionary<string, int> zoneCounts, string key, TextBox numericTextBox, string defaultValue)
        {
            if (numericTextBox != null && int.TryParse(numericTextBox.Text, out int value))
            {
                // Only save if different from default
                if (numericTextBox.Text.Trim() != defaultValue)
                {
                    zoneCounts.Add(key, value);
                }
                else
                {
                    zoneCounts.Add(key, 0); // Use 0 to indicate default should be used
                }
            }
            else
            {
                zoneCounts.Add(key, 0);
            }
        }

        // Helper method to check if text has been edited
        private bool IsTextEdited(TextBox textBox, string originalText)
        {
            if (textBox == null || string.IsNullOrEmpty(originalText)) return true;
            return textBox.Text.Trim() != originalText.Trim();
        }

        private bool _isDataLoaded = false;
        private void LoadFormData(string index)
        {
            _isLoading = true;
            _isDataLoaded = false;

            try
            {
                // Clear all UI state first
                ClearAllCheckboxes();
                ClearAllCheckboxTexts();
                ClearAllNumericValues();
                ClearAllRadioButtons();

                // Clear other controls
                if (newTextBox != null) newTextBox.Text = string.Empty;
                if (SansObjetTextBox != null) SansObjetTextBox.Text = string.Empty;
                if (DateTextBox != null) DateTextBox.Text = string.Empty;
                if (LocauxSommeilCheckBox != null) LocauxSommeilCheckBox.IsChecked = false;

                // Initialize with default texts FIRST
                InitializeCheckboxTexts();
                RestoreAllDefaultTexts();

                // Load saved data if it exists
                var formData = FormDataManager.LoadData(index);
                if (formData == null)
                {
                    return;
                }

                // Load main text boxes
                LoadTextBox(TextBox5, formData.DocumentText);
                LoadTextBox(TextBox3, formData.WorkProgramText);
                LoadTextBox(TextBox4, formData.PresentationText);
                LoadTextBox(TextBox2, formData.RegulationText1);
                LoadTextBox(TextBox1, formData.RegulationText2);

                // Load other text boxes (these don't have default text behavior)
                if (newTextBox != null) newTextBox.Text = formData.NewTextBoxText;
                if (SansObjetTextBox != null) SansObjetTextBox.Text = formData.SecondaryActivity;
                if (DateTextBox != null) DateTextBox.Text = formData.DateText;

                // Load checkboxes with inline null checks
                if (CheckBox_6_1_3 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_1_3"))
                    CheckBox_6_1_3.IsChecked = formData.CheckboxStates["CheckBox_6_1_3"];

                if (CheckBox_6_1_5 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_1_5"))
                    CheckBox_6_1_5.IsChecked = formData.CheckboxStates["CheckBox_6_1_5"];

                if (CheckBox_6_2_1_3 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_3"))
                    CheckBox_6_2_1_3.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_3"];

                if (CheckBox_6_2_1_14 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_14"))
                    CheckBox_6_2_1_14.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_14"];

                if (CheckBox_6_2_1_15 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_15"))
                    CheckBox_6_2_1_15.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_15"];

                if (CheckBox_6_2_1_16 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_16"))
                    CheckBox_6_2_1_16.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_16"];

                if (CheckBox_6_2_1_17 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_17"))
                    CheckBox_6_2_1_17.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_17"];

                if (MainCompartmentCheckBox != null && formData.CheckboxStates.ContainsKey("MainCompartmentCheckBox"))
                    MainCompartmentCheckBox.IsChecked = formData.CheckboxStates["MainCompartmentCheckBox"];

                if (CheckBox_6_2_1_18 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_18"))
                    CheckBox_6_2_1_18.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_18"];

                if (CheckBox_6_2_1_19 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_19"))
                    CheckBox_6_2_1_19.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_19"];

                if (CheckBox_6_2_1_20 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_20"))
                    CheckBox_6_2_1_20.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_20"];

                if (CheckBox_6_2_1_21 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_21"))
                    CheckBox_6_2_1_21.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_21"];

                if (CheckBox_6_2_1_22 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_22"))
                    CheckBox_6_2_1_22.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_22"];

                if (CheckBox_6_2_1_23 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_23"))
                    CheckBox_6_2_1_23.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_23"];

                if (MainDesenfumageCheckBox != null && formData.CheckboxStates.ContainsKey("MainDesenfumageCheckBox"))
                    MainDesenfumageCheckBox.IsChecked = formData.CheckboxStates["MainDesenfumageCheckBox"];

                if (CheckBox_6_2_1_25 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_25"))
                    CheckBox_6_2_1_25.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_25"];

                if (CheckBox_6_2_1_26 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_26"))
                    CheckBox_6_2_1_26.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_26"];

                if (CheckBox_6_2_1_29 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_29"))
                    CheckBox_6_2_1_29.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_29"];

                if (CheckBox_6_2_1_30 != null && formData.CheckboxStates.ContainsKey("CheckBox_6_2_1_30"))
                    CheckBox_6_2_1_30.IsChecked = formData.CheckboxStates["CheckBox_6_2_1_30"];

                if (SansObjetCheckBox != null && formData.CheckboxStates.ContainsKey("SansObjetCheckBox"))
                    SansObjetCheckBox.IsChecked = formData.CheckboxStates["SansObjetCheckBox"];

                // Load checkbox text content with inline null checks
                if (TextBox_6_2_1_18 != null && formData.CheckboxTexts.ContainsKey("TextBox_6_2_1_18"))
                    TextBox_6_2_1_18.Text = formData.CheckboxTexts["TextBox_6_2_1_18"];

                if (TextBox_6_2_1_19 != null && formData.CheckboxTexts.ContainsKey("TextBox_6_2_1_19"))
                    TextBox_6_2_1_19.Text = formData.CheckboxTexts["TextBox_6_2_1_19"];

                if (TextBox_6_2_1_20 != null && formData.CheckboxTexts.ContainsKey("TextBox_6_2_1_20"))
                    TextBox_6_2_1_20.Text = formData.CheckboxTexts["TextBox_6_2_1_20"];

                if (TextBox_6_2_1_21 != null && formData.CheckboxTexts.ContainsKey("TextBox_6_2_1_21"))
                    TextBox_6_2_1_21.Text = formData.CheckboxTexts["TextBox_6_2_1_21"];

                if (TextBox_6_2_1_22 != null && formData.CheckboxTexts.ContainsKey("TextBox_6_2_1_22"))
                    TextBox_6_2_1_22.Text = formData.CheckboxTexts["TextBox_6_2_1_22"];

                if (TextBox_6_2_1_23 != null && formData.CheckboxTexts.ContainsKey("TextBox_6_2_1_23"))
                    TextBox_6_2_1_23.Text = formData.CheckboxTexts["TextBox_6_2_1_23"];

                if (TextBox_6_2_1_25 != null && formData.CheckboxTexts.ContainsKey("TextBox_6_2_1_25"))
                    TextBox_6_2_1_25.Text = formData.CheckboxTexts["TextBox_6_2_1_25"];

                if (TextBox_6_2_1_26 != null && formData.CheckboxTexts.ContainsKey("TextBox_6_2_1_26"))
                    TextBox_6_2_1_26.Text = formData.CheckboxTexts["TextBox_6_2_1_26"];

                if (TextBox_6_2_1_29 != null && formData.CheckboxTexts.ContainsKey("TextBox_6_2_1_29"))
                    TextBox_6_2_1_29.Text = formData.CheckboxTexts["TextBox_6_2_1_29"];

                if (TextBox_6_2_1_30 != null && formData.CheckboxTexts.ContainsKey("TextBox_6_2_1_30"))
                    TextBox_6_2_1_30.Text = formData.CheckboxTexts["TextBox_6_2_1_30"];

                // Load numeric values using helper method
                LoadCheckboxTextWithStyle(TextBox_6_2_1_18, formData.CheckboxTexts, "TextBox_6_2_1_18", "6.2.1.18 Scénarios");
                LoadCheckboxTextWithStyle(TextBox_6_2_1_19, formData.CheckboxTexts, "TextBox_6_2_1_19", "6.2.1.19 Portes à fermeture automatique");
                LoadCheckboxTextWithStyle(TextBox_6_2_1_20, formData.CheckboxTexts, "TextBox_6_2_1_20", "6.2.1.20 Clapets coupe-feu");
                LoadCheckboxTextWithStyle(TextBox_6_2_1_21, formData.CheckboxTexts, "TextBox_6_2_1_21", "6.2.1.21 Réarmement du DAS");
                LoadCheckboxTextWithStyle(TextBox_6_2_1_22, formData.CheckboxTexts, "TextBox_6_2_1_22", "6.2.1.22 Non-arrêt des cabines d'ascenseur");
                LoadCheckboxTextWithStyle(TextBox_6_2_1_23, formData.CheckboxTexts, "TextBox_6_2_1_23", "6.2.1.23 Arrêt technique lié à la fonction de compartimentage");
                LoadCheckboxTextWithStyle(TextBox_6_2_1_25, formData.CheckboxTexts, "TextBox_6_2_1_25", "6.2.1.25 Volets et ouvrants de désenfumage");
                LoadCheckboxTextWithStyle(TextBox_6_2_1_26, formData.CheckboxTexts, "TextBox_6_2_1_26", "6.2.1.26 Dispositif d'évacuation naturelle de fumées de chaleur (DENFC)");
                LoadCheckboxTextWithStyle(TextBox_6_2_1_29, formData.CheckboxTexts, "TextBox_6_2_1_29", "6.2.1.29 Ventilateurs et coffrets de relayage");
                LoadCheckboxTextWithStyle(TextBox_6_2_1_30, formData.CheckboxTexts, "TextBox_6_2_1_30", "6.2.1.30 Arrêt des ventilateurs (arrêt pompier)");

                // Load numeric values
                LoadNumericTextBox(NumericTextBox1, formData.ZoneCounts, "ZDA");
                LoadNumericTextBox(NumericTextBox2, formData.ZoneCounts, "ZDM");
                LoadNumericTextBox(NumericTextBox3, formData.ZoneCounts, "ZA");
                LoadNumericTextBox(NumericTextBox4, formData.ZoneCounts, "ZC");
                LoadNumericTextBox(NumericTextBox5, formData.ZoneCounts, "ZF");

                // Load radio buttons
                if (!string.IsNullOrEmpty(formData.EstablishmentType))
                {
                    SetRadioButtonValue("EstablishmentType", formData.EstablishmentType);
                }

                if (!string.IsNullOrEmpty(formData.SSICategory))
                {
                    SetRadioButtonValue("SSICategory", formData.SSICategory);
                }

                if (!string.IsNullOrEmpty(formData.ZoneType))
                {
                    SetRadioButtonValue("ZoneType", formData.ZoneType);
                }

                // Load sleeping rooms checkbox
                if (LocauxSommeilCheckBox != null)
                    LocauxSommeilCheckBox.IsChecked = formData.HasSleepingRooms;

                // CRITICAL: Update visibility AFTER loading all data
                UpdateCompartmentCheckboxesVisibility();
                UpdateDesenfumageCheckboxesVisibility();

                // Force UI update to ensure binding works
                UpdateLayout();
            }
            finally
            {
                _isLoading = false;
                _isDataLoaded = true;
            }
        }

        // Add this helper method
        private void LoadCheckboxTextWithStyle(TextBox textBox, Dictionary<string, string> checkboxTexts, string key, string defaultValue)
        {
            if (textBox != null && checkboxTexts.ContainsKey(key))
            {
                textBox.Text = checkboxTexts[key];

                // Update style based on whether text matches default
                if (textBox.Text == defaultValue)
                {
                    SetTextBoxDefaultStyle(textBox);
                }
                else
                {
                    SetTextBoxEditedStyle(textBox);
                }
            }
        }
        private void LoadTextBox(TextBox textBox, string savedText)
        {
            if (textBox == null) return;

            if (!string.IsNullOrEmpty(savedText))
            {
                // User has edited this text
                textBox.Text = savedText;
                SetTextBoxEditedStyle(textBox);
            }
            else
            {
                // No saved text, restore default
                RestoreDefaultText(textBox);
            }
        }

        // Helper method to load numeric text box with proper styling
        private void LoadNumericTextBox(TextBox numericTextBox, Dictionary<string, int> zoneCounts, string key)
        {
            if (numericTextBox == null) return;

            if (zoneCounts.ContainsKey(key) && zoneCounts[key] != 0)
            {
                // User has edited this value
                numericTextBox.Text = zoneCounts[key].ToString();
                SetTextBoxEditedStyle(numericTextBox);
            }
            else
            {
                // No saved value or is default, restore default
                RestoreDefaultText(numericTextBox);
            }
        }
        private void ClearAllCheckboxes()
        {
            // Store current loading state
            bool previousLoadingState = _isLoading;

            // Set loading flag to prevent auto-save during clearing
            _isLoading = true;

            try
            {
                // Clear all checkboxes to unchecked state - explicitly set to false
                if (CheckBox_6_1_3 != null) CheckBox_6_1_3.IsChecked = false;
                if (CheckBox_6_1_5 != null) CheckBox_6_1_5.IsChecked = false;
                if (CheckBox_6_2_1_3 != null) CheckBox_6_2_1_3.IsChecked = false;
                if (CheckBox_6_2_1_14 != null) CheckBox_6_2_1_14.IsChecked = false;
                if (CheckBox_6_2_1_15 != null) CheckBox_6_2_1_15.IsChecked = false;
                if (CheckBox_6_2_1_16 != null) CheckBox_6_2_1_16.IsChecked = false;
                if (CheckBox_6_2_1_17 != null) CheckBox_6_2_1_17.IsChecked = false;
                if (MainCompartmentCheckBox != null) MainCompartmentCheckBox.IsChecked = false;
                if (CheckBox_6_2_1_18 != null) CheckBox_6_2_1_18.IsChecked = false;
                if (CheckBox_6_2_1_19 != null) CheckBox_6_2_1_19.IsChecked = false;
                if (CheckBox_6_2_1_20 != null) CheckBox_6_2_1_20.IsChecked = false;
                if (CheckBox_6_2_1_21 != null) CheckBox_6_2_1_21.IsChecked = false;
                if (CheckBox_6_2_1_22 != null) CheckBox_6_2_1_22.IsChecked = false;
                if (CheckBox_6_2_1_23 != null) CheckBox_6_2_1_23.IsChecked = false;
                if (MainDesenfumageCheckBox != null) MainDesenfumageCheckBox.IsChecked = false;
                if (CheckBox_6_2_1_25 != null) CheckBox_6_2_1_25.IsChecked = false;
                if (CheckBox_6_2_1_26 != null) CheckBox_6_2_1_26.IsChecked = false;
                if (CheckBox_6_2_1_29 != null) CheckBox_6_2_1_29.IsChecked = false;
                if (CheckBox_6_2_1_30 != null) CheckBox_6_2_1_30.IsChecked = false;
                if (SansObjetCheckBox != null) SansObjetCheckBox.IsChecked = false;
                if (LocauxSommeilCheckBox != null) LocauxSommeilCheckBox.IsChecked = false;

                // Force UI update
                UpdateCompartmentCheckboxesVisibility();
                UpdateDesenfumageCheckboxesVisibility();
            }
            finally
            {
                // Restore previous loading state
                _isLoading = previousLoadingState;
            }
        }
        private void ClearAllCheckboxTexts()
        {
            // Clear all textboxes associated with checkboxes
            if (TextBox_6_2_1_18 != null) TextBox_6_2_1_18.Text = string.Empty;
            if (TextBox_6_2_1_19 != null) TextBox_6_2_1_19.Text = string.Empty;
            if (TextBox_6_2_1_20 != null) TextBox_6_2_1_20.Text = string.Empty;
            if (TextBox_6_2_1_21 != null) TextBox_6_2_1_21.Text = string.Empty;
            if (TextBox_6_2_1_22 != null) TextBox_6_2_1_22.Text = string.Empty;
            if (TextBox_6_2_1_23 != null) TextBox_6_2_1_23.Text = string.Empty;
            if (TextBox_6_2_1_25 != null) TextBox_6_2_1_25.Text = string.Empty;
            if (TextBox_6_2_1_26 != null) TextBox_6_2_1_26.Text = string.Empty;
            if (TextBox_6_2_1_29 != null) TextBox_6_2_1_29.Text = string.Empty;
            if (TextBox_6_2_1_30 != null) TextBox_6_2_1_30.Text = string.Empty;
        }

        private void ClearAllNumericValues()
        {
            // Reset numeric values to their defaults
            if (NumericTextBox1 != null) NumericTextBox1.Text = " ";
            if (NumericTextBox2 != null) NumericTextBox2.Text = " ";
            if (NumericTextBox3 != null) NumericTextBox3.Text = " ";
            if (NumericTextBox4 != null) NumericTextBox4.Text = " ";
            if (NumericTextBox5 != null) NumericTextBox5.Text = " ";
        }

        private void ClearAllRadioButtons()
        {
            // Clear all radio button selections
            ClearRadioButtonGroup("EstablishmentType");
            ClearRadioButtonGroup("SSICategory");
            ClearRadioButtonGroup("ZoneType");
        }

        private void ClearRadioButtonGroup(string groupName)
        {
            // This method should uncheck all radio buttons in the specified group
            // You'll need to implement this based on how your radio buttons are organized
            // For example, if you have a method to get radio buttons by group:

            // Example implementation - adjust based on your actual radio button structure:
            /*
            var radioButtons = GetRadioButtonsByGroup(groupName);
            foreach (var radioButton in radioButtons)
            {
                if (radioButton != null)
                    radioButton.IsChecked = false;
            }
            */
        }

        // Helper method to restore default texts
        private void RestoreDefaultText(TextBox textBox)
        {
            string defaultText = GetOriginalTextForTextBox(textBox);
            if (!string.IsNullOrEmpty(defaultText))
            {
                textBox.Text = defaultText;
                SetTextBoxDefaultStyle(textBox);
            }
        }
        // Helper method to set default style (with opacity)
        private void SetTextBoxDefaultStyle(TextBox textBox)
        {
            if (IsNumericTextBox(textBox))
            {
                textBox.Foreground = new SolidColorBrush(System.Windows.Media.Color.FromArgb(128, 217, 106, 123));
            }
            else
            {
                textBox.Foreground = new SolidColorBrush(System.Windows.Media.Color.FromArgb(128, 0, 0, 0));
            }
        }
        private bool IsNumericTextBox(TextBox textBox)
        {
            return textBox == NumericTextBox1 || textBox == NumericTextBox2 ||
                   textBox == NumericTextBox3 || textBox == NumericTextBox4 || textBox == NumericTextBox5;
        }

        // Helper method to set edited style (full opacity)
        private void SetTextBoxEditedStyle(TextBox textBox)
        {
            if (IsNumericTextBox(textBox))
            {
                textBox.Foreground = new SolidColorBrush(System.Windows.Media.Color.FromArgb(255, 217, 106, 123));
            }
            else
            {
                textBox.Foreground = new SolidColorBrush(Colors.Black);
            }
        }

        // Helper method to get selected radio button value
        private string GetSelectedRadioButtonValue(string groupName)
        {
            var radioButtons = new List<RadioButton>();

            switch (groupName)
            {
                case "EstablishmentType":
                    radioButtons = new List<RadioButton> {
                FindName("ERP") as RadioButton,
                FindName("ERT") as RadioButton,
                FindName("IGH") as RadioButton,
                FindName("Housing") as RadioButton,
                FindName("ICPE") as RadioButton
            };
                    break;
                case "SSICategory":
                    radioButtons = new List<RadioButton> {
                SSI_A, SSI_B, SSI_C, SSI_D, SSI_E
            };
                    break;
                case "ZoneType":
                    radioButtons = new List<RadioButton> {
                ZoneType_1, ZoneType_2, ZoneType_5, ZoneType_3, ZoneType_4
            };
                    break;
            }

            // Filter out null radio buttons before checking IsChecked
            var selected = radioButtons.Where(rb => rb != null).FirstOrDefault(rb => rb.IsChecked == true);
            return selected?.Content?.ToString() ?? string.Empty;
        }

        // Helper method to set radio button value
        private void SetRadioButtonValue(string groupName, string value)
        {
            switch (groupName)
            {
                case "EstablishmentType":
                    switch (value)
                    {
                        case "ERP": (FindName("ERP") as RadioButton).IsChecked = true; break;
                        case "ERT": (FindName("ERT") as RadioButton).IsChecked = true; break;
                        case "IGH": (FindName("IGH") as RadioButton).IsChecked = true; break;
                        case "Housing": (FindName("Housing") as RadioButton).IsChecked = true; break;
                        case "ICPE": (FindName("ICPE") as RadioButton).IsChecked = true; break;
                    }
                    break;
                case "SSICategory":
                    switch (value)
                    {
                        case "A": SSI_A.IsChecked = true; break;
                        case "B": SSI_B.IsChecked = true; break;
                        case "C": SSI_C.IsChecked = true; break;
                        case "D": SSI_D.IsChecked = true; break;
                        case "E": SSI_E.IsChecked = true; break;
                    }
                    break;
                case "ZoneType":
                    switch (value)
                    {
                        case "1": ZoneType_1.IsChecked = true; break;
                        case "2a": ZoneType_2.IsChecked = true; break;
                        case "2b": ZoneType_5.IsChecked = true; break;
                        case "3": ZoneType_3.IsChecked = true; break;
                        case "4": ZoneType_4.IsChecked = true; break;
                    }
                    break;
            }
        }

        // Update visibility methods (you'll need to implement these based on your existing logic)
        private void UpdateCompartmentCheckboxesVisibility()
        {
            bool isVisible = MainCompartmentCheckBox?.IsChecked ?? false;

            if (CheckBox_6_2_1_18 != null)
                CheckBox_6_2_1_18.Visibility = isVisible ? Visibility.Visible : Visibility.Collapsed;

            if (CheckBox_6_2_1_19 != null)
                CheckBox_6_2_1_19.Visibility = isVisible ? Visibility.Visible : Visibility.Collapsed;

            if (CheckBox_6_2_1_20 != null)
                CheckBox_6_2_1_20.Visibility = isVisible ? Visibility.Visible : Visibility.Collapsed;

            if (CheckBox_6_2_1_21 != null)
                CheckBox_6_2_1_21.Visibility = isVisible ? Visibility.Visible : Visibility.Collapsed;

            if (CheckBox_6_2_1_22 != null)
                CheckBox_6_2_1_22.Visibility = isVisible ? Visibility.Visible : Visibility.Collapsed;

            if (CheckBox_6_2_1_23 != null)
                CheckBox_6_2_1_23.Visibility = isVisible ? Visibility.Visible : Visibility.Collapsed;
        }

        private void UpdateDesenfumageCheckboxesVisibility()
        {
            bool isVisible = MainDesenfumageCheckBox?.IsChecked ?? false;

            if (CheckBox_6_2_1_25 != null)
                CheckBox_6_2_1_25.Visibility = isVisible ? Visibility.Visible : Visibility.Collapsed;

            if (CheckBox_6_2_1_26 != null)
                CheckBox_6_2_1_26.Visibility = isVisible ? Visibility.Visible : Visibility.Collapsed;

            if (CheckBox_6_2_1_29 != null)
                CheckBox_6_2_1_29.Visibility = isVisible ? Visibility.Visible : Visibility.Collapsed;

            if (CheckBox_6_2_1_30 != null)
                CheckBox_6_2_1_30.Visibility = isVisible ? Visibility.Visible : Visibility.Collapsed;
        }
        private string GetOriginalTextForTextBox(TextBox textBox)
        {
            if (textBox == null) return string.Empty;

            if (textBox == TextBox1)
                return "Des tableaux répétiteurs d'exploitation complètent l'exploitation des matériels centraux. Ces équipements sont disposés respectivement:\n\n•1 TRE SDI au RDC";
            else if (textBox == TextBox2)
                return "La surveillance des équipements centraux est assurée par le personnel désigné par le chef d'établissement.";
            else if (textBox == TextBox3)
                return "Le programme des travaux comprend la création d'un hall d'accueil.\nL'installation initiale d'un SSI de catégorie A, étendu à l'ensemble de l'établissement, est prévue.\nLe concept de sécurité sera conforme au type X.";
            else if (textBox == TextBox4)
                return "L'établissement \"xxxx\" se compose d'un bâtiment distribué sur 3 niveaux dont un sous-sol. Il comprend des chambres et divers locaux.";
            else if (textBox == TextBox5)
                return "• Plans du rez-de-chaussée et PHASE R+1 PC daté du 22/04/2022\n\n\n• Avis de sécurité du 26/04/2022";
            else if (textBox == NumericTextBox1)
                return " ";
            else if (textBox == NumericTextBox2)
                return " ";
            else if (textBox == NumericTextBox3)
                return " ";
            else if (textBox == NumericTextBox4)
                return " ";
            else if (textBox == NumericTextBox5)
                return " ";

            return string.Empty;
        }
        private bool IsDefaultText(TextBox textBox, string text)
        {
            string originalText = GetOriginalTextForTextBox(textBox);
            return !string.IsNullOrEmpty(originalText) && text.Trim() == originalText.Trim();
        }
        private void HandleTextChanged(TextBox textBox, string originalText)
        {
            if (_isLoading) return;

            // Don't trigger during focus events when text is being cleared
            if (textBox.IsFocused && string.IsNullOrEmpty(textBox.Text))
                return;

            if (IsDefaultText(textBox, textBox.Text))
            {
                SetTextBoxDefaultStyle(textBox);
            }
            else
            {
                SetTextBoxEditedStyle(textBox);
            }
        }
        private void RestoreAllDefaultTexts()
        {
            RestoreDefaultText(TextBox1);
            RestoreDefaultText(TextBox2);
            RestoreDefaultText(TextBox3);
            RestoreDefaultText(TextBox4);
            RestoreDefaultText(TextBox5);
            RestoreDefaultText(NumericTextBox1);
            RestoreDefaultText(NumericTextBox2);
            RestoreDefaultText(NumericTextBox3);
            RestoreDefaultText(NumericTextBox4);
            RestoreDefaultText(NumericTextBox5);
        }
        private void TextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (sender is TextBox textBox)
            {
                Debug.WriteLine($"TextBox lost focus: {textBox.Name}");

                if (string.IsNullOrWhiteSpace(textBox.Text))
                {
                    // Restore default text if textbox is empty
                    RestoreDefaultText(textBox);
                }
                else
                {
                    // Check if the text is back to default or has been edited
                    if (IsDefaultText(textBox, textBox.Text))
                    {
                        SetTextBoxDefaultStyle(textBox);
                    }
                    else
                    {
                        SetTextBoxEditedStyle(textBox);
                    }
                }
            }
        }
    }
}