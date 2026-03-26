using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Data.SQLite;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using Microsoft.Win32;
using MessageBox = System.Windows.MessageBox;
using ComboBox= System.Windows.Controls.ComboBox;
using CheckBox= System.Windows.Controls.CheckBox;
using TextBox= System.Windows.Controls.TextBox;
using Button= System.Windows.Controls.Button;
using Orientation = System.Windows.Controls.Orientation;
using OpenFileDialog=System.Windows.Forms.OpenFileDialog;
using ToolTip= System.Windows.Controls.ToolTip;
namespace French
{
    /// <summary>
    /// Interaction logic for GeneralInformation.xaml
    /// </summary>
    public partial class GeneralInformation : Window
    {

        public static string selectedDbPath;

        // Define a simple Contact class
        public class Contact
        {
            public string Name { get; set; }
            public string Phone { get; set; }
            public string Email { get; set; }
        }

        public class Client
        {
            public int Id { get; set; }
            public string ClientName { get; set; }
        }

        public class Project
        {
            public string ProjectName { get; set; }
        }

        public GeneralInformation()  // Changed from MainWindow to GeneralInformation
        {
            InitializeComponent();
            InitializeDatabaseConnection();
        }

        private void InitializeDatabaseConnection()
        {
            try
            {
                string appDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string txtFilePath = Path.Combine(appDirectory, "SelectedDatabasePath.txt");

                if (File.Exists(txtFilePath))
                {
                    selectedDbPath = File.ReadAllText(txtFilePath).Trim();

                    // Add validation for the path
                    if (!string.IsNullOrEmpty(selectedDbPath))
                    {
                        // Check if directory exists
                        string directory = Path.GetDirectoryName(selectedDbPath);
                        if (!Directory.Exists(directory))
                        {
                            MessageBox.Show($"The database directory does not exist: {directory}",
                                          "Directory Not Found",
                                          MessageBoxButton.OK,
                                          MessageBoxImage.Warning);
                            return;
                        }

                        EnsureClientsTableExists();
                        LoadClients();
                    }
                }
                else
                {
                    MessageBox.Show("Database path file not found in project directory.",
                                   "Initialization Warning",
                                   MessageBoxButton.OK,
                                   MessageBoxImage.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Initialization error: {ex.Message}",
                              "Startup Error",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
            }
        }
        private void ResetFormControls()
        {
            // Reset all textboxes
            AddressTextBox1.Text = string.Empty;
            TypeTextBox.Text = string.Empty;
            CategoryTextBox.Text = string.Empty;
            COSSI_AmountTextBox.Text = string.Empty;
            MDE_AmountTextBox.Text = string.Empty;
            AUDIT_AmountTextBox.Text = string.Empty;
            ETOSF_AmountTextBox.Text = string.Empty;
            ETCALO_AmountTextBox.Text = string.Empty;
            Misc_DescriptionTextBox.Text = string.Empty;
            InitialAmountTextBox.Text = string.Empty;
            AmendmentAmountTextBox.Text = string.Empty;
            FinalAmountTextBox.Text = string.Empty;
            PlannedHoursTextBox.Text = string.Empty;
            ProjectOwnerTextBox.Text = string.Empty;
            TechnicalControllerTextBox.Text = string.Empty;
            ProjectCityTextBox.Text = string.Empty;
            ProjectContactTextBox.Text = string.Empty;
            ProjectEmailTextBox.Text = string.Empty;
            ProjectPhoneTextBox.Text = string.Empty;
            ProjectPostalCodeTextBox.Text = string.Empty;

            // Reset ComboBox (if used)
            TypeComboBox.SelectedIndex = -1;

            // Reset CheckBoxes
            COSSI_Checkbox.IsChecked = false;
            MDE_Checkbox.IsChecked = false;
            AUDIT_Checkbox.IsChecked = false;
            ETOSF_Checkbox.IsChecked = false;
            ETCALO_Checkbox.IsChecked = false;
            Misc_Checkbox.IsChecked = false;
            Misc1_Checkbox.IsChecked = false;
            // Reset DatePickers
            OpeningDatePicker.SelectedDate = null;
            DeadlineDatePicker.SelectedDate = null;

            // Reset ComboBox visibility (if needed)
            TypeComboBox.Visibility = Visibility.Hidden;
            TypeTextBox.Visibility = Visibility.Visible;
            FileNameTextBox.Text = string.Empty;
        }



        private void ClientComboBox_Loaded(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrEmpty(selectedDbPath))
                {

                    return;
                }

                string dbPath = selectedDbPath;
                string connectionString = $"Data Source={dbPath};Version=3;";
                List<Client> clients = new List<Client>();

                using (SQLiteConnection connection = new SQLiteConnection(connectionString))
                {
                    connection.Open();
                    string selectQuery = "SELECT Id, ClientName FROM Clients";
                    using (SQLiteCommand command = new SQLiteCommand(selectQuery, connection))
                    using (SQLiteDataReader reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            clients.Add(new Client
                            {
                                Id = reader.GetInt32(0),
                                ClientName = reader.GetString(1)
                            });
                        }
                    }
                }

                ClientComboBox.ItemsSource = clients;
                ClientComboBox.DisplayMemberPath = "ClientName";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading clients: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void EnsureClientsTableExists()
        {
            try
            {
                if (string.IsNullOrEmpty(selectedDbPath))
                {
                    return;
                }

                string dbPath = selectedDbPath;
                string connString = $"Data Source={dbPath};Version=3;";

                using (var conn = new SQLiteConnection(connString))
                {
                    conn.Open();
                    string createTableQuery = @"
                        CREATE TABLE IF NOT EXISTS Clients (
                            Id INTEGER PRIMARY KEY AUTOINCREMENT,
                            ClientName TEXT NOT NULL UNIQUE,
                            Address TEXT,
                            PostalCode TEXT,
                            City TEXT,
                            Contact TEXT,
                            Phone TEXT,
                            Email TEXT,
                            Position TEXT
                        );";

                    using (var cmd = new SQLiteCommand(createTableQuery, conn))
                    {
                        cmd.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error ensuring table exists: {ex.Message}", "Database Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ClientComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            try
            {
                if (ClientComboBox.SelectedItem == null || string.IsNullOrEmpty(selectedDbPath))
                    return;

                SetClientInfoControlsEnabled(true);

                if (ClientComboBox.SelectedItem is Client selectedClient)
                {
                    LoadProjectsForClient(selectedClient.ClientName);
                    LoadClientDetails(selectedClient.Id);
                    LoadFirstContactInfo(selectedClient.ClientName);
                }
            }
            catch (SQLiteException sqlEx)
            {
                MessageBox.Show($"Database error loading client details: {sqlEx.Message}",
                              "Database Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading client details: {ex.Message}",
                              "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void LoadFirstContactInfo(string clientName)
        {
            try
            {
                string dbPath = selectedDbPath;
                string connString = $"Data Source={dbPath};Version=3;";

                using (SQLiteConnection conn = new SQLiteConnection(connString))
                {
                    conn.Open();
                    string query = "SELECT Contact, Phone, Email FROM Clients WHERE ClientName = @ClientName LIMIT 1;";
                    using (SQLiteCommand cmd = new SQLiteCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@ClientName", clientName);
                        using (SQLiteDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                // Load and set first contact
                                SetFirstComboBoxItem(ContactNameComboBox, reader["Contact"]?.ToString());

                                // Load and set first phone
                                SetFirstComboBoxItem(PhoneComboBox, reader["Phone"]?.ToString());

                                // Load and set first email
                                SetFirstComboBoxItem(EmailComboBox, reader["Email"]?.ToString());
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading contact info: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void SetContactComboBoxItems(ComboBox comboBox, IEnumerable<Contact> contacts, bool autoSelectFirst = false)
        {
            if (contacts != null && contacts.Any())
            {
                // Create a new collection to avoid modifying the original
                var contactList = new ObservableCollection<Contact>(contacts);

                comboBox.ItemsSource = contactList;
                comboBox.DisplayMemberPath = "Name"; // Show contact names in the combo box

                // Only select first item if explicitly requested
                if (autoSelectFirst)
                {
                    comboBox.SelectedIndex = 0;
                }
                else
                {
                    comboBox.SelectedIndex = -1; // No automatic selection
                }
            }
            else
            {
                comboBox.ItemsSource = null;
                comboBox.SelectedIndex = -1;
            }
        }

        private void RefreshContactComboBoxItems(ComboBox comboBox, string clientName)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(clientName))
                {
                    comboBox.ItemsSource = null;
                    return;
                }

                string dbPath = selectedDbPath;
                string connString = $"Data Source={dbPath};Version=3;";

                using (SQLiteConnection conn = new SQLiteConnection(connString))
                {
                    conn.Open();

                    // Query to get all contacts for the selected client
                    string query = @"
                SELECT ContactName AS Name, Telephone AS Phone, Email 
                FROM Contact 
                WHERE ClientName = @ClientName
                ORDER BY ContactName";

                    var contacts = new List<Contact>();

                    using (SQLiteCommand cmd = new SQLiteCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@ClientName", clientName);

                        using (SQLiteDataReader reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                contacts.Add(new Contact
                                {
                                    Name = reader["Name"].ToString(),
                                    Phone = reader["Phone"]?.ToString(),
                                    Email = reader["Email"]?.ToString()
                                });
                            }
                        }
                    }

                    // Don't auto-select the first item
                    SetContactComboBoxItems(comboBox, contacts, autoSelectFirst: false);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error refreshing contact list: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
                comboBox.ItemsSource = null;
            }
        }
        private void SetFirstComboBoxItem(ComboBox comboBox, string commaSeparatedValues)
        {
            if (!string.IsNullOrEmpty(commaSeparatedValues))
            {
                var items = commaSeparatedValues.Split(',')
                              .Select(x => x.Trim())
                              .Where(x => !string.IsNullOrEmpty(x))
                              .ToList();

                comboBox.ItemsSource = new ObservableCollection<string>(items);
                comboBox.SelectedIndex = items.Count > 0 ? 0 : -1;
            }
            else
            {
                comboBox.ItemsSource = null;
                comboBox.SelectedIndex = -1;
            }
        }
        private void SetClientInfoControlsEnabled(bool enabled)
        {
            AddressTextBox.IsEnabled = enabled;
            PostalCodeTextBox.IsEnabled = enabled;
            CityTextBox.IsEnabled = enabled;
            PositionTextBox.IsEnabled = enabled;

            ContactNameTextBox.Visibility = enabled ? Visibility.Collapsed : Visibility.Visible;
            ContactNameComboBox.Visibility = enabled ? Visibility.Visible : Visibility.Collapsed;
            EmailTextBox.Visibility = enabled ? Visibility.Collapsed : Visibility.Visible;
            EmailComboBox.Visibility = enabled ? Visibility.Visible : Visibility.Collapsed;
            PhoneComboBox.Visibility = enabled ? Visibility.Visible : Visibility.Collapsed;
            PhoneTextBox.Visibility = enabled ? Visibility.Collapsed : Visibility.Visible;
        }

        private void LoadClientDetails(int clientId)
        {
            try
            {
                string dbPath = selectedDbPath;
                string connectionString = $"Data Source={dbPath};Version=3;";

                using (SQLiteConnection connection = new SQLiteConnection(connectionString))
                {
                    connection.Open();

                    // Load basic client info
                    string query = "SELECT * FROM Clients WHERE Id = @Id";
                    using (SQLiteCommand command = new SQLiteCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@Id", clientId);
                        using (SQLiteDataReader reader = command.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                AddressTextBox.Text = reader["Address"]?.ToString() ?? "";
                                PostalCodeTextBox.Text = reader["PostalCode"]?.ToString() ?? "";
                                CityTextBox.Text = reader["City"]?.ToString() ?? "";
                                PositionTextBox.Text = reader["Position"]?.ToString() ?? "";
                            }
                        }
                    }

                    // Load contacts from Contact table
                    string contactQuery = "SELECT ContactName, Telephone, Email FROM Contact WHERE ClientName = @ClientName";
                    using (SQLiteCommand contactCmd = new SQLiteCommand(contactQuery, connection))
                    {
                        contactCmd.Parameters.AddWithValue("@ClientName", (ClientComboBox.SelectedItem as Client)?.ClientName);

                        var contacts = new ObservableCollection<Contact>();
                        using (SQLiteDataReader contactReader = contactCmd.ExecuteReader())
                        {
                            while (contactReader.Read())
                            {
                                contacts.Add(new Contact
                                {
                                    Name = contactReader["ContactName"].ToString(),
                                    Phone = contactReader["Telephone"]?.ToString(),
                                    Email = contactReader["Email"]?.ToString()
                                });
                            }
                        }

                        ContactNameComboBox.ItemsSource = contacts;
                        ContactNameComboBox.DisplayMemberPath = "Name";
                        ContactNameComboBox.SelectedIndex = -1; // Don't auto-select
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading client details: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void NewClientCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            try
            {
                bool isNewClient = NewClientCheckBox.IsChecked == true;

                // Enable/disable textboxes based on checkbox state
                AddressTextBox.IsEnabled = isNewClient;
                PostalCodeTextBox.IsEnabled = isNewClient;
                CityTextBox.IsEnabled = isNewClient;
                PhoneTextBox.IsEnabled = isNewClient;
                EmailTextBox.IsEnabled = isNewClient;
                PositionTextBox.IsEnabled = isNewClient;
                ContactNameTextBox.IsEnabled = isNewClient;
                ClientNameTextBox.IsEnabled = isNewClient;

                // Show/hide controls based on checkbox state
                ClientComboBox.Visibility = isNewClient ? Visibility.Collapsed : Visibility.Visible;
                ClientNameTextBox.Visibility = isNewClient ? Visibility.Visible : Visibility.Collapsed;

                // Hide comboboxes and show textboxes in client section
                ContactNameComboBox.Visibility = Visibility.Collapsed;
                ContactNameTextBox.Visibility = Visibility.Visible;
                EmailComboBox.Visibility = Visibility.Collapsed;
                EmailTextBox.Visibility = Visibility.Visible;
                PhoneComboBox.Visibility = Visibility.Collapsed;
                PhoneTextBox.Visibility = Visibility.Visible;

                if (isNewClient)
                {
                    ClearClientFields();
                }
                else
                {
                    // When unchecking, ensure the selected client's data is loaded
                    if (ClientComboBox.SelectedItem is Client selectedClient)
                    {
                        LoadClientDetails(selectedClient.Id);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error in new client checkbox: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ClearClientFields()
        {
            // Clear all textboxes
            AddressTextBox.Text = string.Empty;
            PostalCodeTextBox.Text = string.Empty;
            CityTextBox.Text = string.Empty;
            PhoneTextBox.Text = string.Empty;
            EmailTextBox.Text = string.Empty;
            PositionTextBox.Text = string.Empty;
            ContactNameTextBox.Text = string.Empty;
            ClientNameTextBox.Text = string.Empty;

            // Clear combobox selections
            ClientComboBox.SelectedIndex = -1;
            ContactNameComboBox.SelectedIndex = -1;
            EmailComboBox.SelectedIndex = -1;
            PhoneComboBox.SelectedIndex = -1;
        }


        private void NewProjectCheckBox1_Checked(object sender, RoutedEventArgs e)
        {
            try
            {
                ProjectTextBox.Visibility = Visibility.Visible;
                ProjectComboBox.Visibility = Visibility.Collapsed;

                AddressTextBox1.IsEnabled = true;
                TypeTextBox.Visibility = Visibility.Collapsed;
                TypeComboBox.Visibility = Visibility.Visible;
                CategoryTextBox.IsEnabled = true;
                ProjectPostalCodeTextBox.IsEnabled = true;
                ProjectCityTextBox.IsEnabled = true;
                ProjectContactTextBox.IsEnabled = true;
                ProjectPhoneTextBox.IsEnabled = true;
                ProjectEmailTextBox.IsEnabled = true;
                OpeningDatePicker.IsEnabled = true;
                DeadlineDatePicker.IsEnabled = true;

                COSSI_Checkbox.IsEnabled = true;
                MDE_Checkbox.IsEnabled = true;
                AUDIT_Checkbox.IsEnabled = true;
                ETOSF_Checkbox.IsEnabled = true;
                ETCALO_Checkbox.IsEnabled = true;
                Misc_Checkbox.IsEnabled = true;
                Misc1_Checkbox.IsEnabled = true;
                InitialAmountTextBox.IsEnabled = true;
                AmendmentAmountTextBox.IsEnabled = true;
                PlannedHoursTextBox.IsEnabled = true;
                FinalAmountTextBox.IsEnabled = true;

                ClearProjectFields();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error in new project checkbox: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }


        private void LoadProjectsForClient(string clientName)
        {
            try
            {
                if (string.IsNullOrEmpty(clientName))
                    return;

                List<Project> projects = new List<Project>();
                string dbPath = selectedDbPath;
                string connectionString = $"Data Source={dbPath};Version=3;";

                using (var connection = new SQLiteConnection(connectionString))
                {
                    connection.Open();

                    string query = "SELECT ProjectName FROM Project WHERE ClientName = @ClientName;";
                    using (var cmd = new SQLiteCommand(query, connection))
                    {
                        cmd.Parameters.AddWithValue("@ClientName", clientName);
                        using (var reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                projects.Add(new Project
                                {
                                    ProjectName = reader["ProjectName"].ToString()
                                });
                            }
                        }
                    }
                }

                ProjectComboBox.ItemsSource = projects;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading projects: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ProjectComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            ResetFormControls();
            try
            {
                ProjectCityTextBox.IsEnabled = true;
                ProjectContactTextBox.IsEnabled = true;
                ProjectEmailTextBox.IsEnabled = true;
                ProjectPhoneTextBox.IsEnabled = true;
                ProjectPostalCodeTextBox.IsEnabled = true;
                AddressTextBox1.IsEnabled = true;
                CategoryTextBox.IsEnabled = true;
                OpeningDatePicker.IsEnabled = true;
                DeadlineDatePicker.IsEnabled = true;
                TypeComboBox.Visibility = Visibility.Visible;
                TypeTextBox.Visibility = Visibility.Collapsed;

                if (NewProjectCheckBox1.IsChecked == false &&
                    ProjectComboBox.SelectedItem is Project selectedProject &&
                    ClientComboBox.SelectedItem is Client selectedClient)
                {
                    COSSI_Checkbox.IsEnabled = true;
                    ProjectOwnerTextBox.IsEnabled = true;
                    TechnicalControllerTextBox.IsEnabled = true;
                    MDE_Checkbox.IsEnabled = true;
                    AUDIT_Checkbox.IsEnabled = true;
                    ETOSF_Checkbox.IsEnabled = true;
                    ETCALO_Checkbox.IsEnabled = true;
                    Misc_Checkbox.IsEnabled = true;
                    Misc1_Checkbox.IsEnabled = true;

                    InitialAmountTextBox.IsEnabled = true;
                    AmendmentAmountTextBox.IsEnabled = true;
                    PlannedHoursTextBox.IsEnabled = true;

                    LoadProjectDetails(selectedProject.ProjectName, selectedClient.ClientName);
                    LoadMissions(selectedProject.ProjectName);
                    LoadStakeholders(selectedProject.ProjectName);
                    CreateProjectDetailsFile(selectedProject.ProjectName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error in project selection: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void CreateProjectDetailsFile(string projectName)
        {
            try
            {
                // Get the project's executable directory
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string detailsDirectory = Path.Combine(projectDirectory, "ProjectDetails");
                Directory.CreateDirectory(detailsDirectory);

                // Create a safe filename
                string safeProjectName = string.Join("_", projectName.Split(Path.GetInvalidFileNameChars()));
                string filePath = Path.Combine(detailsDirectory, $"{safeProjectName}_details.txt");

                // Get information from UI controls
                string address = AddressTextBox1.Text;
                string postalCode = ProjectPostalCodeTextBox.Text;
                string city = ProjectCityTextBox.Text;
                string projectOwner = ProjectOwnerTextBox.Text;
                string technicalController = TechnicalControllerTextBox.Text;

                // Get additional fields from your database query
                string projectType = TypeComboBox.Text; // or TypeTextBox.Text if visible
                string projectCategory = CategoryTextBox.Text;
                string openingDate = OpeningDatePicker.SelectedDate?.ToString("yyyy-MM-dd") ?? "N/A";
                string deadline = DeadlineDatePicker.SelectedDate?.ToString("yyyy-MM-dd") ?? "N/A";
                string fileNumber = FileNameTextBox.Text; // You'll need to get this from your database or UI

                // Create the file content with all details
                string fileContent = $"Project Name: {projectName}\n" +
                                   $"Address: {address}\n" +
                                   $"Postal Code: {postalCode}\n" +
                                   $"City: {city}\n" +
                                   $"Project Owner: {projectOwner}\n" +
                                   $"Technical Controller: {technicalController}\n" +
                                   $"Project Type: {projectType}\n" +
                                   $"Project Category: {projectCategory}\n" +
                                   $"Opening Date: {openingDate}\n" +
                                   $"Deadline: {deadline}\n" +
                                   $"File Number: {fileNumber}\n" +
                                   $"Generated on: {DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")}";

                File.WriteAllText(filePath, fileContent);
                Debug.WriteLine($"Project details saved to: {filePath}");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error creating project details file: {ex.Message}",
                               "Error",
                               MessageBoxButton.OK,
                               MessageBoxImage.Error);
            }
        }
        private void LoadMissions(string projectName)
        {
            try
            {
                if (string.IsNullOrEmpty(projectName)) return;

                string dbPath = selectedDbPath;
                string connectionString = $"Data Source={dbPath};Version=3;";

                var checkboxes = new Dictionary<string, CheckBox>
        {
            { "COSSI", COSSI_Checkbox },
            { "MDE", MDE_Checkbox },
            { "AUDIT", AUDIT_Checkbox },
            { "ETOSF", ETOSF_Checkbox },
            { "ETCALO", ETCALO_Checkbox },
            { "MISC", Misc_Checkbox },
            { "MISC1", Misc1_Checkbox }
        };

                var amountTextBoxes = new Dictionary<string, TextBox>
        {
            { "COSSI", COSSI_AmountTextBox },
            { "MDE", MDE_AmountTextBox },
            { "AUDIT", AUDIT_AmountTextBox },
            { "ETOSF", ETOSF_AmountTextBox },
            { "ETCALO", ETCALO_AmountTextBox },
            { "MISC1", Misc1_AmountTextBox } // Corrected key
        };

                var hoursTextBoxes = new Dictionary<string, TextBox>
        {
            { "COSSI", COSSI_HoursTextBox },
            { "MDE", MDE_HoursTextBox },
            { "AUDIT", AUDIT_HoursTextBox },
            { "ETOSF", ETOSF_HoursTextBox },
            { "ETCALO", ETCALO_HoursTextBox },
            { "MISC1", Misc1_HoursTextBox } // Corrected key
        };

                using var conn = new SQLiteConnection(connectionString);
                conn.Open();

                string query = @"SELECT MissionType, Amount, Hours, AmendmentAmount, FinalAmount, PlannedHours, Description
                         FROM Missions WHERE ProjectName = @ProjectName";

                using var cmd = new SQLiteCommand(query, conn);
                cmd.Parameters.AddWithValue("@ProjectName", projectName);

                using var reader = cmd.ExecuteReader();
                bool amendmentSet = false, plannedHoursSet = false, finalAmountSet = false;

                while (reader.Read())
                {
                    string missionType = reader["MissionType"].ToString();
                    string amountStr = reader["Amount"].ToString();
                    string hoursStr = reader["Hours"].ToString();
                    string description = reader["Description"] as string ?? string.Empty;

                    if (checkboxes.ContainsKey(missionType))
                        checkboxes[missionType].IsChecked = true;

                    if (missionType == "MISC")
                    {
                        Misc_DescriptionTextBox.Text = description;
                    }
                    else
                    {
                        if (amountTextBoxes.TryGetValue(missionType, out var amtBox) &&
                            double.TryParse(amountStr, out double amount))
                            amtBox.Text = amount.ToString("0.##");

                        if (hoursTextBoxes.TryGetValue(missionType, out var hrsBox) &&
                            int.TryParse(hoursStr, out int hours))
                            hrsBox.Text = hours.ToString();
                    }

                    if (!amendmentSet)
                    {
                        AmendmentAmountTextBox.Text = reader["AmendmentAmount"].ToString();
                        amendmentSet = true;
                    }

                    if (!finalAmountSet && reader["FinalAmount"] != DBNull.Value)
                    {
                        FinalAmountTextBox.Text = reader["FinalAmount"].ToString();
                        finalAmountSet = true;
                    }

                    if (!plannedHoursSet)
                    {
                        PlannedHoursTextBox.Text = reader["PlannedHours"].ToString();
                        plannedHoursSet = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error loading missions: " + ex.Message, "Database Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void LoadProjectDetails(string projectName, string clientName)
        {
            try
            {
                if (string.IsNullOrEmpty(projectName)) return;

                string dbPath = selectedDbPath;
                string connectionString = $"Data Source={dbPath};Version=3;";

                using (var connection = new SQLiteConnection(connectionString))
                {
                    connection.Open();

                    string query = @"SELECT Address, Type, Category, OpeningDate, Deadline, FileNumber,
                     PostalCode, City, Contact, Phone, Email
                     FROM Project 
                     WHERE ProjectName = @ProjectName 
                     AND ClientName = @ClientName COLLATE NOCASE;";

                    using (var cmd = new SQLiteCommand(query, connection))
                    {
                        cmd.Parameters.AddWithValue("@ProjectName", projectName.Trim());
                        cmd.Parameters.AddWithValue("@ClientName", clientName.Trim());

                        using (var reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                AddressTextBox1.Text = reader["Address"]?.ToString() ?? "";
                                string projectType = reader["Type"]?.ToString() ?? "";
                                TypeTextBox.Text = projectType;

                                foreach (ComboBoxItem item in TypeComboBox.Items)
                                {
                                    if (item.Content.ToString() == projectType)
                                    {
                                        TypeComboBox.SelectedItem = item;
                                        break;
                                    }
                                }

                                CategoryTextBox.Text = reader["Category"]?.ToString() ?? "";
                                ProjectPostalCodeTextBox.Text = reader["PostalCode"]?.ToString() ?? "";
                                ProjectCityTextBox.Text = reader["City"]?.ToString() ?? "";
                                ProjectContactTextBox.Text = reader["Contact"]?.ToString() ?? "";
                                ProjectPhoneTextBox.Text = reader["Phone"]?.ToString() ?? "";
                                ProjectEmailTextBox.Text = reader["Email"]?.ToString() ?? "";

                                if (DateTime.TryParse(reader["OpeningDate"]?.ToString(), out DateTime od))
                                    OpeningDatePicker.SelectedDate = od;

                                if (DateTime.TryParse(reader["Deadline"]?.ToString(), out DateTime dl))
                                    DeadlineDatePicker.SelectedDate = dl;

                                FileNameTextBox.Text = reader["FileNumber"]?.ToString() ?? "";
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading project: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void LoadStakeholders(string projectName)
        {
            try
            {
                if (string.IsNullOrEmpty(projectName)) return;

                string dbPath = selectedDbPath;
                string connectionString = $"Data Source={dbPath};Version=3;";

                using (var connection = new SQLiteConnection(connectionString))
                {
                    connection.Open();

                    string query = @"SELECT ProjectOwner, TechnicalController 
                                    FROM StakeHolders 
                                    WHERE ProjectName = @ProjectName COLLATE NOCASE
                                    ORDER BY LastUpdated DESC
                                    LIMIT 1;";

                    using (var cmd = new SQLiteCommand(query, connection))
                    {
                        cmd.Parameters.AddWithValue("@ProjectName", projectName.Trim());

                        using (var reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                ProjectOwnerTextBox.Text = reader["ProjectOwner"]?.ToString() ?? "";
                                TechnicalControllerTextBox.Text = reader["TechnicalController"]?.ToString() ?? "";
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading stakeholders: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void SaveProjectButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrEmpty(selectedDbPath))
                {
                    MessageBox.Show("Please select a database first.", "Database Not Selected", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                string dbPath = selectedDbPath;
                string connString = $"Data Source={dbPath};Version=3;";
                string fileNumber = FileNameTextBox.Text.Trim();

                string projectName = NewProjectCheckBox1.IsChecked == true ?
                    ProjectTextBox.Text.Trim() :
                    ProjectComboBox.Text.Trim();

                string address = AddressTextBox1.Text.Trim();
                string type = TypeComboBox.Visibility == Visibility.Visible
                    ? (TypeComboBox.SelectedItem as ComboBoxItem)?.Content.ToString()
                    : TypeTextBox.Text.Trim();

                string category = CategoryTextBox.Text.Trim();
                DateTime? openingDate = OpeningDatePicker.SelectedDate;
                DateTime? deadline = DeadlineDatePicker.SelectedDate;
                string postalCode = ProjectPostalCodeTextBox.Text.Trim();
                string city = ProjectCityTextBox.Text.Trim();
                string contact = ProjectContactTextBox.Text.Trim();
                string phone = ProjectPhoneTextBox.Text.Trim();
                string email = ProjectEmailTextBox.Text.Trim();

                Client selectedClient = ClientComboBox.SelectedItem as Client;
                string clientName = selectedClient?.ClientName;

                if (string.IsNullOrWhiteSpace(projectName) || string.IsNullOrWhiteSpace(clientName))
                {
                    MessageBox.Show("Project Name and Client must be selected.", "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                using (var connection = new SQLiteConnection(connString))
                {
                    connection.Open();
                    CreateProjectTableIfNotExists(connection);

                    if (NewProjectCheckBox1.IsChecked == true)
                    {
                        InsertProject(connection, projectName, address, type, category,
                            openingDate, deadline, clientName, fileNumber, postalCode,
                            city, contact, phone, email);
                        MessageBox.Show("Project saved successfully!", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                    else
                    {
                        UpdateProject(connection, projectName, address, type, category,
                            openingDate, deadline, clientName, fileNumber, postalCode,
                            city, contact, phone, email);
                        MessageBox.Show("Project updated successfully!", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                }

                SaveMissionDetails(connString, projectName);
                SaveStakeholders(projectName, ProjectOwnerTextBox.Text.Trim(), TechnicalControllerTextBox.Text.Trim());

                ClearAllFields();
                LoadProjectsForClient(clientName);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message, "Database Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void CreateProjectTableIfNotExists(SQLiteConnection conn)
        {
            string createTableQuery = @"
                CREATE TABLE IF NOT EXISTS Project (
                    Id INTEGER PRIMARY KEY AUTOINCREMENT,
                    ProjectName TEXT NOT NULL,
                    Address TEXT,
                    Type TEXT,
                    Category TEXT,
                    OpeningDate TEXT,
                    Deadline TEXT,
                    ClientName TEXT NOT NULL,
                    FOREIGN KEY(ClientName) REFERENCES Clients(ClientName)
                );";
            using var cmd = new SQLiteCommand(createTableQuery, conn);
            cmd.ExecuteNonQuery();
        }

        private void InsertProject(SQLiteConnection conn, string name, string address, string type,
    string category, DateTime? open, DateTime? deadline, string client, string fileNumber,
    string postalCode, string city, string contact, string phone, string email)
        {
            string insertQuery = @"
INSERT INTO Project (ProjectName, Address, Type, Category, OpeningDate, Deadline, 
    ClientName, FileNumber, PostalCode, City, Contact, Phone, Email)
VALUES (@name, @address, @type, @category, @open, @deadline, @client, @fileNumber,
    @postalCode, @city, @contact, @phone, @email);";

            using var cmd = new SQLiteCommand(insertQuery, conn);
            cmd.Parameters.AddWithValue("@name", name);
            cmd.Parameters.AddWithValue("@address", address);
            cmd.Parameters.AddWithValue("@type", type);
            cmd.Parameters.AddWithValue("@category", category);
            cmd.Parameters.AddWithValue("@open", open?.ToString("yyyy-MM-dd") ?? "");
            cmd.Parameters.AddWithValue("@deadline", deadline?.ToString("yyyy-MM-dd") ?? "");
            cmd.Parameters.AddWithValue("@client", client);
            cmd.Parameters.AddWithValue("@fileNumber", fileNumber);
            cmd.Parameters.AddWithValue("@postalCode", postalCode);
            cmd.Parameters.AddWithValue("@city", city);
            cmd.Parameters.AddWithValue("@contact", contact);
            cmd.Parameters.AddWithValue("@phone", phone);
            cmd.Parameters.AddWithValue("@email", email);
            cmd.ExecuteNonQuery();
        }

        private void UpdateProject(SQLiteConnection conn, string name, string address, string type,
            string category, DateTime? open, DateTime? deadline, string client, string fileNumber,
            string postalCode, string city, string contact, string phone, string email)
        {
            string updateQuery = @"
UPDATE Project SET
    Address = @address,
    Type = @type,
    Category = @category,
    OpeningDate = @open,
    Deadline = @deadline,
    FileNumber = @fileNumber,
    PostalCode = @postalCode,
    City = @city,
    Contact = @contact,
    Phone = @phone,
    Email = @email
WHERE ProjectName = @name AND ClientName = @client COLLATE NOCASE;";

            using var cmd = new SQLiteCommand(updateQuery, conn);
            cmd.Parameters.AddWithValue("@address", address);
            cmd.Parameters.AddWithValue("@type", type);
            cmd.Parameters.AddWithValue("@category", category);
            cmd.Parameters.AddWithValue("@open", open?.ToString("yyyy-MM-dd") ?? "");
            cmd.Parameters.AddWithValue("@deadline", deadline?.ToString("yyyy-MM-dd") ?? "");
            cmd.Parameters.AddWithValue("@fileNumber", fileNumber);
            cmd.Parameters.AddWithValue("@postalCode", postalCode);
            cmd.Parameters.AddWithValue("@city", city);
            cmd.Parameters.AddWithValue("@contact", contact);
            cmd.Parameters.AddWithValue("@phone", phone);
            cmd.Parameters.AddWithValue("@email", email);
            cmd.Parameters.AddWithValue("@name", name);
            cmd.Parameters.AddWithValue("@client", client);
            cmd.ExecuteNonQuery();
        }




        private void SaveMissionDetails(string connString, string projectName)
        {
            try
            {
                using var conn = new SQLiteConnection(connString);
                conn.Open();

                string createTable = @"
        CREATE TABLE IF NOT EXISTS Missions (
            Id INTEGER PRIMARY KEY AUTOINCREMENT,
            ProjectName TEXT,
            MissionType TEXT,
            Amount REAL,
            Hours INTEGER,
            AmendmentAmount REAL,
            FinalAmount REAL,
            PlannedHours INTEGER,
            Description TEXT,
            FOREIGN KEY(ProjectName) REFERENCES Project(ProjectName)
        );";
                using (var cmd = new SQLiteCommand(createTable, conn))
                {
                    cmd.ExecuteNonQuery();
                }

                string deleteQuery = "DELETE FROM Missions WHERE ProjectName = @ProjectName";
                using (var deleteCmd = new SQLiteCommand(deleteQuery, conn))
                {
                    deleteCmd.Parameters.AddWithValue("@ProjectName", projectName);
                    deleteCmd.ExecuteNonQuery();
                }

                string insertQuery = @"
        INSERT INTO Missions (ProjectName, MissionType, Amount, Hours, AmendmentAmount, FinalAmount, PlannedHours, Description)
        VALUES (@ProjectName, @MissionType, @Amount, @Hours, @AmendmentAmount, @FinalAmount, @PlannedHours, @Description);";

                var missionTypes = new[] { "COSSI", "MDE", "AUDIT", "ETOSF", "ETCALO", "MISC", "MISC1" };
                var checkboxes = new[] { COSSI_Checkbox, MDE_Checkbox, AUDIT_Checkbox, ETOSF_Checkbox, ETCALO_Checkbox, Misc_Checkbox, Misc1_Checkbox };

                var amountDict = new Dictionary<string, TextBox>
        {
            { "COSSI", COSSI_AmountTextBox },
            { "MDE", MDE_AmountTextBox },
            { "AUDIT", AUDIT_AmountTextBox },
            { "ETOSF", ETOSF_AmountTextBox },
            { "ETCALO", ETCALO_AmountTextBox },
            { "MISC1", Misc1_AmountTextBox }
        };

                var hoursDict = new Dictionary<string, TextBox>
        {
            { "COSSI", COSSI_HoursTextBox },
            { "MDE", MDE_HoursTextBox },
            { "AUDIT", AUDIT_HoursTextBox },
            { "ETOSF", ETOSF_HoursTextBox },
            { "ETCALO", ETCALO_HoursTextBox },
            { "MISC1", Misc1_HoursTextBox }
        };

                double.TryParse(AmendmentAmountTextBox.Text, out double amendment);
                double.TryParse(FinalAmountTextBox.Text, out double finalAmount);
                int.TryParse(PlannedHoursTextBox.Text, out int totalHours);

                for (int i = 0; i < missionTypes.Length; i++)
                {
                    if (checkboxes[i].IsChecked == true)
                    {
                        string type = missionTypes[i];
                        string description = type == "MISC" ? Misc_DescriptionTextBox.Text.Trim() : null;

                        double amount = 0;
                        int hours = 0;

                        if (type != "MISC")
                        {
                            if (amountDict.TryGetValue(type, out var amountBox))
                                double.TryParse(amountBox.Text, out amount);
                            if (hoursDict.TryGetValue(type, out var hoursBox))
                                int.TryParse(hoursBox.Text, out hours);
                        }

                        using var insertCmd = new SQLiteCommand(insertQuery, conn);
                        insertCmd.Parameters.AddWithValue("@ProjectName", projectName);
                        insertCmd.Parameters.AddWithValue("@MissionType", type);
                        insertCmd.Parameters.AddWithValue("@Amount", amount);
                        insertCmd.Parameters.AddWithValue("@Hours", hours);
                        insertCmd.Parameters.AddWithValue("@AmendmentAmount", amendment);
                        insertCmd.Parameters.AddWithValue("@FinalAmount", finalAmount);
                        insertCmd.Parameters.AddWithValue("@PlannedHours", totalHours);
                        insertCmd.Parameters.AddWithValue("@Description", description);
                        insertCmd.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error saving missions: " + ex.Message, "Database Error", MessageBoxButton.OK, MessageBoxImage.Error);
                throw;
            }
        }

        public static void SaveStakeholders(string projectName, string projectOwner, string technicalController)
        {
            try
            {
                if (string.IsNullOrEmpty(selectedDbPath)) return;

                string dbPath = selectedDbPath;
                string connString = $"Data Source={dbPath};Version=3;";

                using var conn = new SQLiteConnection(connString);
                conn.Open();

                string createTable = @"
                    CREATE TABLE IF NOT EXISTS StakeHolders (
                        Id INTEGER PRIMARY KEY AUTOINCREMENT,
                        ProjectOwner TEXT NOT NULL,
                        TechnicalController TEXT NOT NULL,
                        ProjectName TEXT NOT NULL,
                        LastUpdated DATETIME,
                        FOREIGN KEY(ProjectName) REFERENCES Project(ProjectName)
                    );";
                using (var cmd = new SQLiteCommand(createTable, conn))
                {
                    cmd.ExecuteNonQuery();
                }

                string deleteOld = "DELETE FROM StakeHolders WHERE ProjectName = @ProjectName;";
                using (var cmd = new SQLiteCommand(deleteOld, conn))
                {
                    cmd.Parameters.AddWithValue("@ProjectName", projectName);
                    cmd.ExecuteNonQuery();
                }

                string insertQuery = @"
                    INSERT INTO StakeHolders (ProjectOwner, TechnicalController, ProjectName, LastUpdated)
                    VALUES (@Owner, @Controller, @ProjectName, CURRENT_TIMESTAMP);";

                using (var cmd = new SQLiteCommand(insertQuery, conn))
                {
                    cmd.Parameters.AddWithValue("@Owner", projectOwner);
                    cmd.Parameters.AddWithValue("@Controller", technicalController);
                    cmd.Parameters.AddWithValue("@ProjectName", projectName);
                    cmd.ExecuteNonQuery();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saving stakeholders: {ex.Message}", "Database Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ClearAllFields()
        {
            try
            {
                Misc1_Checkbox.IsChecked = false;
                Misc1_AmountTextBox.Text = "";
                Misc1_HoursTextBox.Text = "";

                // Client Section
                NewClientCheckBox.IsChecked = false;
                ClientComboBox.SelectedIndex = -1;
                ClientComboBox.Visibility = Visibility.Visible;
                ClientNameTextBox.Text = "";
                ClientNameTextBox.Visibility = Visibility.Collapsed;
                AddressTextBox.Text = "";
                PostalCodeTextBox.Text = "";
                CityTextBox.Text = "";
                ContactNameTextBox.Text = "";
                ContactNameComboBox.SelectedIndex = -1;
                ContactNameComboBox.Visibility = Visibility.Collapsed;
                ContactNameTextBox.Visibility = Visibility.Visible;
                PhoneComboBox.SelectedIndex = -1;
                PhoneComboBox.Visibility = Visibility.Collapsed;
                PhoneTextBox.Visibility = Visibility.Visible;
                EmailComboBox.SelectedIndex = -1;
                EmailComboBox.Visibility = Visibility.Collapsed;
                EmailTextBox.Visibility = Visibility.Visible;
                PhoneTextBox.Text = "";
                EmailTextBox.Text = "";
                PositionTextBox.Text = "";

                // Project Section
                NewProjectCheckBox1.IsChecked = false;
                ProjectComboBox.SelectedIndex = -1;
                ProjectTextBox.Text = "";
                ProjectTextBox.Visibility = Visibility.Collapsed;
                AddressTextBox1.Text = "";
                TypeTextBox.Text = "";
                TypeTextBox.Visibility = Visibility.Visible;
                TypeComboBox.SelectedIndex = -1;
                TypeComboBox.Visibility = Visibility.Hidden;
                CategoryTextBox.Text = "";
                ProjectPostalCodeTextBox.Text = "";
                ProjectCityTextBox.Text = "";
                ProjectContactTextBox.Text = "";
                ProjectPhoneTextBox.Text = "";
                ProjectEmailTextBox.Text = "";
                OpeningDatePicker.SelectedDate = null;
                DeadlineDatePicker.SelectedDate = null;

                // Mission Section
                COSSI_Checkbox.IsChecked = false;
                COSSI_AmountTextBox.Text = "";
                MDE_Checkbox.IsChecked = false;
                MDE_AmountTextBox.Text = "";
                AUDIT_Checkbox.IsChecked = false;
                AUDIT_AmountTextBox.Text = "";
                ETOSF_Checkbox.IsChecked = false;
                ETOSF_AmountTextBox.Text = "";
                ETCALO_Checkbox.IsChecked = false;
                ETCALO_AmountTextBox.Text = "";
                Misc_Checkbox.IsChecked = false;
                Misc_DescriptionTextBox.Text = "";
                InitialAmountTextBox.Text = "";
                AmendmentAmountTextBox.Text = "";
                PlannedHoursTextBox.Text = "";
                FileNameTextBox.Text = "";

                // Stakeholders Section
                ProjectOwnerTextBox.Text = "";
                TechnicalControllerTextBox.Text = "";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error clearing fields: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ClearProjectFields()
        {
            Misc1_Checkbox.IsChecked = false;
            Misc1_AmountTextBox.Text = "";
            Misc1_HoursTextBox.Text = "";

            ProjectTextBox.Text = string.Empty;
            AddressTextBox1.Text = string.Empty;
            CategoryTextBox.Text = string.Empty;
            TypeComboBox.SelectedIndex = -1;
            ProjectPostalCodeTextBox.Text = string.Empty;
            ProjectCityTextBox.Text = string.Empty;
            ProjectContactTextBox.Text = string.Empty;
            ProjectPhoneTextBox.Text = string.Empty;
            ProjectEmailTextBox.Text = string.Empty;
            OpeningDatePicker.SelectedDate = null;
            DeadlineDatePicker.SelectedDate = null;

            COSSI_Checkbox.IsChecked = false;
            MDE_Checkbox.IsChecked = false;
            AUDIT_Checkbox.IsChecked = false;
            ETOSF_Checkbox.IsChecked = false;
            ETCALO_Checkbox.IsChecked = false;
            Misc_Checkbox.IsChecked = false;

            ProjectOwnerTextBox.Text = string.Empty;
            TechnicalControllerTextBox.Text = string.Empty;
            InitialAmountTextBox.Text = string.Empty;
            AmendmentAmountTextBox.Text = string.Empty;
            PlannedHoursTextBox.Text = string.Empty;

            ProjectOwnerTextBox.IsEnabled = true;
            TechnicalControllerTextBox.IsEnabled = true;
            ProjectComboBox.SelectedIndex = -1;
        }

        private void NewProjectCheckBox1_Unchecked(object sender, RoutedEventArgs e)
        {
            try
            {
                ProjectTextBox.Visibility = Visibility.Collapsed;
                ProjectComboBox.Visibility = Visibility.Visible;

                AddressTextBox1.IsEnabled = false;
                TypeTextBox.IsEnabled = false;
                CategoryTextBox.IsEnabled = false;
                ProjectPostalCodeTextBox.IsEnabled = false;
                ProjectCityTextBox.IsEnabled = false;
                ProjectContactTextBox.IsEnabled = false;
                ProjectPhoneTextBox.IsEnabled = false;
                ProjectEmailTextBox.IsEnabled = false;
                OpeningDatePicker.IsEnabled = false;
                DeadlineDatePicker.IsEnabled = false;

                COSSI_Checkbox.IsEnabled = false;
                COSSI_AmountTextBox.IsEnabled = false;
                MDE_Checkbox.IsEnabled = false;
                MDE_AmountTextBox.IsEnabled = false;
                AUDIT_Checkbox.IsEnabled = false;
                AUDIT_AmountTextBox.IsEnabled = false;
                ETOSF_Checkbox.IsEnabled = false;
                ETOSF_AmountTextBox.IsEnabled = false;
                ETCALO_Checkbox.IsEnabled = false;
                ETCALO_AmountTextBox.IsEnabled = false;
                Misc1_Checkbox.IsEnabled = false;
                Misc1_AmountTextBox.IsEnabled = false;
                Misc1_HoursTextBox.IsEnabled = false;
                Misc_Checkbox.IsEnabled = false;
                Misc_DescriptionTextBox.IsEnabled = false;

                InitialAmountTextBox.IsEnabled = false;
                AmendmentAmountTextBox.IsEnabled = false;
                PlannedHoursTextBox.IsEnabled = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error in project checkbox unchecked: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void MissionCheckbox_Checked(object sender, RoutedEventArgs e)
        {
            try
            {
                if (sender is CheckBox checkbox)
                {
                    UpdateProjectAmount();
                    UpdateProjectHours();

                    // Enable Amount TextBox
                    string amountTextBoxName = checkbox.Name.Replace("_Checkbox", "_AmountTextBox");
                    if (FindName(amountTextBoxName) is TextBox amountTextBox)
                    {
                        amountTextBox.IsEnabled = true;
                    }

                    // Handle different checkbox types
                    switch (checkbox.Name)
                    {
                        case "Misc_Checkbox":
                            Misc_DescriptionTextBox.IsEnabled = true;
                            break;

                        default:
                            string hoursTextBoxName = checkbox.Name.Replace("_Checkbox", "_HoursTextBox");
                            if (FindName(hoursTextBoxName) is TextBox hoursTextBox)
                            {
                                hoursTextBox.IsEnabled = true;
                            }
                            break;
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error in mission checkbox checked: {ex.Message}", "Error",
                               MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void MissionCheckbox_Unchecked(object sender, RoutedEventArgs e)
        {
            try
            {
                if (sender is CheckBox checkbox)
                {
                    UpdateProjectAmount();
                    UpdateProjectHours();

                    // Disable and clear Amount TextBox
                    string amountTextBoxName = checkbox.Name.Replace("_Checkbox", "_AmountTextBox");
                    if (FindName(amountTextBoxName) is TextBox amountTextBox)
                    {
                        amountTextBox.IsEnabled = false;
                        amountTextBox.Text = "";
                    }

                    // Handle different checkbox types
                    switch (checkbox.Name)
                    {
                        case "Misc_Checkbox":
                            // Special handling for MISC checkbox
                            Misc_DescriptionTextBox.IsEnabled = false;
                            Misc_DescriptionTextBox.Text = "";
                            break;

                        default:
                            // Disable and clear Hours TextBox for all other checkboxes
                            string hoursTextBoxName = checkbox.Name.Replace("_Checkbox", "_HoursTextBox");
                            if (FindName(hoursTextBoxName) is TextBox hoursTextBox)
                            {
                                hoursTextBox.IsEnabled = false;
                                hoursTextBox.Text = "";
                            }
                            break;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error in mission checkbox unchecked: {ex.Message}", "Error",
                               MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void NewClientCheckBox_Unchecked(object sender, RoutedEventArgs e)
        {
            try
            {
                // Show combobox and hide new client textbox
                ClientComboBox.Visibility = Visibility.Visible;
                ClientNameTextBox.Visibility = Visibility.Collapsed;

                // Show comboboxes and hide textboxes in client section
                ContactNameComboBox.Visibility = Visibility.Visible;
                ContactNameTextBox.Visibility = Visibility.Collapsed;
                EmailComboBox.Visibility = Visibility.Visible;
                EmailTextBox.Visibility = Visibility.Collapsed;
                PhoneComboBox.Visibility = Visibility.Visible;
                PhoneTextBox.Visibility = Visibility.Collapsed;

                // Disable editing of fields (they'll be populated from selected client)
                AddressTextBox.IsEnabled = false;
                PostalCodeTextBox.IsEnabled = false;
                CityTextBox.IsEnabled = false;
                PhoneTextBox.IsEnabled = false;
                EmailTextBox.IsEnabled = false;
                PositionTextBox.IsEnabled = false;
                ContactNameTextBox.IsEnabled = false;

                // If a client is selected, load their data
                if (ClientComboBox.SelectedItem is Client selectedClient)
                {
                    LoadClientDetails(selectedClient.Id);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error in client checkbox unchecked: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void UpdateProjectAmount()
        {
            try
            {
                double total = 0;
                TextBox[] amountBoxes = { COSSI_AmountTextBox, MDE_AmountTextBox, AUDIT_AmountTextBox,
                                ETOSF_AmountTextBox, ETCALO_AmountTextBox, Misc1_AmountTextBox };
                CheckBox[] checkboxes = { COSSI_Checkbox, MDE_Checkbox, AUDIT_Checkbox,
                                ETOSF_Checkbox, ETCALO_Checkbox,Misc1_Checkbox };

                for (int i = 0; i < checkboxes.Length; i++)
                {
                    if (checkboxes[i].IsChecked == true)
                    {
                        if (double.TryParse(amountBoxes[i].Text, out double val))
                            total += val;
                    }
                }

                InitialAmountTextBox.Text = total.ToString("F2");
                UpdateFinalAmount();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error updating project amount: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }


        private void UpdateFinalAmount()
        {
            try
            {
                if (double.TryParse(InitialAmountTextBox.Text, out double initialAmount) &&
                    double.TryParse(AmendmentAmountTextBox.Text, out double amendment))
                {
                    double finalAmount = initialAmount + amendment;
                    FinalAmountTextBox.Text = finalAmount.ToString("F2");
                }
                else
                {
                    FinalAmountTextBox.Text = InitialAmountTextBox.Text;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error updating final amount: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void AmendmentAmount_TextChanged(object sender, TextChangedEventArgs e)
        {
            UpdateFinalAmount();
        }

        private void MissionAmount_TextChanged(object sender, TextChangedEventArgs e)
        {
            UpdateProjectAmount();
        }
        private void UpdateProjectHours()
        {
            try
            {
                int totalHours = 0;
                TextBox[] hoursBoxes = { COSSI_HoursTextBox, MDE_HoursTextBox, AUDIT_HoursTextBox,
                               ETOSF_HoursTextBox, ETCALO_HoursTextBox, Misc1_HoursTextBox };
                CheckBox[] checkboxes = { COSSI_Checkbox, MDE_Checkbox, AUDIT_Checkbox,
                                ETOSF_Checkbox, ETCALO_Checkbox,  Misc1_Checkbox };

                for (int i = 0; i < checkboxes.Length; i++)
                {
                    if (checkboxes[i].IsChecked == true)
                    {
                        if (int.TryParse(hoursBoxes[i].Text, out int hours))
                            totalHours += hours;
                    }
                }

                PlannedHoursTextBox.Text = totalHours.ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error updating project hours: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void MissionHours_TextChanged(object sender, TextChangedEventArgs e)
        {
            UpdateProjectHours();
        }
        private void ContactNameComboBox_DropDownOpened(object sender, EventArgs e)
        {
            RefreshComboBoxItems(ContactNameComboBox, "Contact");
        }

        private void PhoneComboBox_DropDownOpened(object sender, EventArgs e)
        {
            RefreshComboBoxItems(PhoneComboBox, "Phone");
        }

        private void EmailComboBox_DropDownOpened(object sender, EventArgs e)
        {
            RefreshComboBoxItems(EmailComboBox, "Email");
        }

        private void RefreshComboBoxItems(ComboBox comboBox, string columnName)
        {
            try
            {
                string selectedClient = (ClientComboBox.SelectedItem as Client)?.ClientName;
                if (string.IsNullOrWhiteSpace(selectedClient)) return;

                string dbPath = selectedDbPath;
                string connString = $"Data Source={dbPath};Version=3;";

                using (SQLiteConnection conn = new SQLiteConnection(connString))
                {
                    conn.Open();

                    if (comboBox == ContactNameComboBox)
                    {
                        // Load all contacts for the client
                        string query = "SELECT ContactName AS Name, Telephone AS Phone, Email FROM Contact WHERE ClientName = @ClientName";
                        var contacts = new ObservableCollection<Contact>();

                        using (SQLiteCommand cmd = new SQLiteCommand(query, conn))
                        {
                            cmd.Parameters.AddWithValue("@ClientName", selectedClient);
                            using (SQLiteDataReader reader = cmd.ExecuteReader())
                            {
                                while (reader.Read())
                                {
                                    contacts.Add(new Contact
                                    {
                                        Name = reader["Name"].ToString(),
                                        Phone = reader["Phone"]?.ToString(),
                                        Email = reader["Email"]?.ToString()
                                    });
                                }
                            }
                        }

                        comboBox.ItemsSource = contacts;
                        comboBox.DisplayMemberPath = "Name";
                    }
                    else if (comboBox == PhoneComboBox || comboBox == EmailComboBox)
                    {
                        // For phone/email comboboxes, get distinct values from contacts
                        string field = comboBox == PhoneComboBox ? "Telephone" : "Email";
                        string query = $"SELECT DISTINCT {field} FROM Contact WHERE ClientName = @ClientName AND {field} IS NOT NULL";

                        var values = new ObservableCollection<string>();
                        using (SQLiteCommand cmd = new SQLiteCommand(query, conn))
                        {
                            cmd.Parameters.AddWithValue("@ClientName", selectedClient);
                            using (SQLiteDataReader reader = cmd.ExecuteReader())
                            {
                                while (reader.Read())
                                {
                                    values.Add(reader[0].ToString());
                                }
                            }
                        }

                        comboBox.ItemsSource = values;
                    }

                    comboBox.SelectedIndex = -1; // Don't auto-select
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error refreshing {comboBox.Name}: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ContactNameComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (ContactNameComboBox.SelectedItem is Contact selectedContact)
            {
                // Hide comboboxes and show textboxes
                PhoneComboBox.Visibility = Visibility.Collapsed;
                PhoneTextBox.Visibility = Visibility.Visible;
                EmailComboBox.Visibility = Visibility.Collapsed;
                EmailTextBox.Visibility = Visibility.Visible;

                // Set the values from the selected contact
                PhoneTextBox.Text = selectedContact.Phone ?? "";
                EmailTextBox.Text = selectedContact.Email ?? "";

                PhoneTextBox.IsEnabled = true;
                EmailTextBox.IsEnabled = true;
            }
            else
            {
                // No contact selected - clear the fields
                PhoneTextBox.Text = "";
                EmailTextBox.Text = "";

                // Restore default visibility based on whether we're in new client mode
                bool isNewClient = NewClientCheckBox.IsChecked == true;
                PhoneComboBox.Visibility = isNewClient ? Visibility.Collapsed : Visibility.Visible;
                PhoneTextBox.Visibility = isNewClient ? Visibility.Visible : Visibility.Collapsed;
                EmailComboBox.Visibility = isNewClient ? Visibility.Collapsed : Visibility.Visible;
                EmailTextBox.Visibility = isNewClient ? Visibility.Visible : Visibility.Collapsed;
            }
        }

        private void PhoneComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            HandleComboBoxSelection(PhoneComboBox, "Phone");
        }

        private void EmailComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            HandleComboBoxSelection(EmailComboBox, "Email");
        }

        private void UpdateClientInfo(string clientName, string columnName, string newValue)
        {
            try
            {
                if (string.IsNullOrEmpty(clientName)) return;

                string dbPath = selectedDbPath;
                string connString = $"Data Source={dbPath};Version=3;";

                using (SQLiteConnection conn = new SQLiteConnection(connString))
                {
                    conn.Open();

                    // First get existing values
                    string getQuery = $"SELECT {columnName} FROM Clients WHERE ClientName = @ClientName;";
                    string existingValues;

                    using (SQLiteCommand getCmd = new SQLiteCommand(getQuery, conn))
                    {
                        getCmd.Parameters.AddWithValue("@ClientName", clientName);
                        existingValues = getCmd.ExecuteScalar()?.ToString();
                    }

                    // Update with new value
                    string updatedValues = string.IsNullOrEmpty(existingValues)
                        ? newValue
                        : $"{existingValues}, {newValue}";

                    string updateQuery = $"UPDATE Clients SET {columnName} = @Value WHERE ClientName = @ClientName;";

                    using (SQLiteCommand updateCmd = new SQLiteCommand(updateQuery, conn))
                    {
                        updateCmd.Parameters.AddWithValue("@Value", updatedValues);
                        updateCmd.Parameters.AddWithValue("@ClientName", clientName);
                        updateCmd.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error updating {columnName}: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void HandleComboBoxSelection(ComboBox comboBox, string columnName)
        {
            try
            {
                if (comboBox.SelectedItem == null) return;

                string selectedClient = ClientComboBox.Text?.Trim();
                if (string.IsNullOrWhiteSpace(selectedClient)) return;

                string selectedValue = comboBox.SelectedItem.ToString();

                // If this was a multi-value field, split and get the first selected item
                if (selectedValue.Contains(','))
                {
                    selectedValue = selectedValue.Split(',')[0].Trim();
                }

                // Update the corresponding fields when a selection is made
                switch (columnName)
                {
                    case "Contact":
                        if (PhoneComboBox.Items.Contains(selectedValue))
                            PhoneComboBox.SelectedItem = selectedValue;
                        if (EmailComboBox.Items.Contains(selectedValue))
                            EmailComboBox.SelectedItem = selectedValue;
                        break;

                    case "Phone":
                        if (ContactNameComboBox.Items.Contains(selectedValue))
                            ContactNameComboBox.SelectedItem = selectedValue;
                        break;

                    case "Email":
                        if (ContactNameComboBox.Items.Contains(selectedValue))
                            ContactNameComboBox.SelectedItem = selectedValue;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error handling {columnName} selection: {ex.Message}", "Error",
                               MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void LoadClients()
        {
            try
            {
                if (string.IsNullOrEmpty(selectedDbPath)) return;

                // Remember the currently selected client
                string currentSelection = ClientComboBox.SelectedItem?.ToString();

                string dbPath = selectedDbPath;
                string connString = $"Data Source={dbPath};Version=3;";
                var clients = new List<Client>();

                using (var conn = new SQLiteConnection(connString))
                {
                    conn.Open();
                    string query = "SELECT Id, ClientName FROM Clients ORDER BY ClientName ASC";

                    using (var cmd = new SQLiteCommand(query, conn))
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            clients.Add(new Client
                            {
                                Id = reader.GetInt32(0),
                                ClientName = reader.GetString(1)
                            });
                        }
                    }
                }

                ClientComboBox.ItemsSource = clients;
                ClientComboBox.DisplayMemberPath = "ClientName";

                // Try to restore the selection
                if (!string.IsNullOrEmpty(currentSelection))
                {
                    var clientToSelect = clients.FirstOrDefault(c => c.ClientName == currentSelection);
                    if (clientToSelect != null)
                    {
                        ClientComboBox.SelectedItem = clientToSelect;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Failed to load clients: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void SearchTextBox1_TextChanged(object sender, TextChangedEventArgs e)
        {
            try
            {
                string searchText = SearchTextBox1.Text.Trim();

                if (string.IsNullOrEmpty(searchText))
                {
                    // If search box is empty, load all clients with selection preservation
                    LoadClients();
                    return;
                }

                string currentSelection = ClientComboBox.SelectedItem?.ToString();
                string dbPath = selectedDbPath;
                string connectionString = $"Data Source={dbPath};Version=3;";

                List<Client> filteredClients = new List<Client>();

                using (var connection = new SQLiteConnection(connectionString))
                {
                    connection.Open();

                    // Search query updated to filter only by ClientName
                    string query = @"SELECT Id, ClientName FROM Clients 
                             WHERE ClientName LIKE @SearchText COLLATE NOCASE
                             ORDER BY ClientName ASC";

                    using (var cmd = new SQLiteCommand(query, connection))
                    {
                        cmd.Parameters.AddWithValue("@SearchText", $"%{searchText}%");

                        using (var reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                filteredClients.Add(new Client
                                {
                                    Id = reader.GetInt32(0),
                                    ClientName = reader["ClientName"].ToString()
                                });
                            }
                        }
                    }
                }

                // Update the ClientComboBox with filtered results
                ClientComboBox.ItemsSource = filteredClients;
                ClientComboBox.DisplayMemberPath = "ClientName";

                // Try to restore the selection if it exists in filtered results
                if (!string.IsNullOrEmpty(currentSelection))
                {
                    var clientToSelect = filteredClients.FirstOrDefault(c =>
                        c.ClientName.Equals(currentSelection, StringComparison.OrdinalIgnoreCase));

                    if (clientToSelect != null)
                    {
                        ClientComboBox.SelectedItem = clientToSelect;
                    }
                    else if (filteredClients.Count > 0)
                    {
                        ClientComboBox.SelectedIndex = 0;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error searching clients: {ex.Message}", "Error",
                                MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void UpdateContactInDatabase(string selectedClient, string newContact)
        {
            try
            {
                if (string.IsNullOrEmpty(selectedClient)) return;

                string dbPath = selectedDbPath;
                string connString = $"Data Source={dbPath};Version=3;";

                using (SQLiteConnection conn = new SQLiteConnection(connString))
                {
                    conn.Open();
                    string updateQuery = "UPDATE Clients SET Contact = CASE WHEN Contact IS NULL THEN @NewContact ELSE Contact || ',' || @NewContact END WHERE ClientName = @ClientName;";

                    using (SQLiteCommand updateCmd = new SQLiteCommand(updateQuery, conn))
                    {
                        updateCmd.Parameters.AddWithValue("@NewContact", newContact);
                        updateCmd.Parameters.AddWithValue("@ClientName", selectedClient);
                        updateCmd.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error updating contact: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private string ShowContactInputDialog()
        {
            try
            {
                var inputBox = new Window
                {
                    Title = "Enter New Contact",
                    Width = 300,
                    Height = 150,
                    WindowStartupLocation = WindowStartupLocation.CenterOwner,
                    Owner = this
                };

                var stackPanel = new StackPanel { Margin = new Thickness(10) };
                var textBox = new TextBox { Width = 200, Margin = new Thickness(0, 0, 0, 10) };
                var submitButton = new Button { Content = "Add", Width = 100 };

                submitButton.Click += (sender, e) =>
                {
                    string contact = textBox.Text?.Trim();
                    if (!string.IsNullOrEmpty(contact))
                    {
                        inputBox.DialogResult = true;
                    }
                    else
                    {
                        MessageBox.Show("Please enter a contact.", "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                };

                stackPanel.Children.Add(new TextBlock { Text = "Enter New Contact:" });
                stackPanel.Children.Add(textBox);
                stackPanel.Children.Add(submitButton);

                inputBox.Content = stackPanel;
                inputBox.ShowDialog();

                return inputBox.DialogResult == true ? textBox.Text?.Trim() : null;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error showing contact dialog: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return null;
            }
        }

        private void LoadContactListForClient(string clientName)
        {
            try
            {
                string dbPath = selectedDbPath;
                string connString = $"Data Source={dbPath};Version=3;";

                using (SQLiteConnection conn = new SQLiteConnection(connString))
                {
                    conn.Open();
                    string query = "SELECT Contact, Phone, Email FROM Clients WHERE ClientName = @ClientName;";
                    using (SQLiteCommand cmd = new SQLiteCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@ClientName", clientName);
                        using (SQLiteDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                // Get the current ItemsSource or create a new one if null
                                var contactItems = ContactNameComboBox.ItemsSource as ObservableCollection<string> ??
                                                  new ObservableCollection<string>();
                                var phoneItems = PhoneComboBox.ItemsSource as ObservableCollection<string> ??
                                                 new ObservableCollection<string>();
                                var emailItems = EmailComboBox.ItemsSource as ObservableCollection<string> ??
                                                new ObservableCollection<string>();

                                // Clear existing items
                                contactItems.Clear();
                                phoneItems.Clear();
                                emailItems.Clear();

                                // Add contacts
                                string contacts = reader["Contact"]?.ToString();
                                if (!string.IsNullOrEmpty(contacts))
                                {
                                    foreach (var contact in contacts.Split(',').Select(x => x.Trim()))
                                    {
                                        contactItems.Add(contact);
                                    }
                                }

                                // Add phones
                                string phones = reader["Phone"]?.ToString();
                                if (!string.IsNullOrEmpty(phones))
                                {
                                    foreach (var phone in phones.Split(',').Select(x => x.Trim()))
                                    {
                                        phoneItems.Add(phone);
                                    }
                                }

                                // Add emails
                                string emails = reader["Email"]?.ToString();
                                if (!string.IsNullOrEmpty(emails))
                                {
                                    foreach (var email in emails.Split(',').Select(x => x.Trim()))
                                    {
                                        emailItems.Add(email);
                                    }
                                }

                                // Set ItemsSource if not already set
                                if (ContactNameComboBox.ItemsSource == null)
                                    ContactNameComboBox.ItemsSource = contactItems;
                                if (PhoneComboBox.ItemsSource == null)
                                    PhoneComboBox.ItemsSource = phoneItems;
                                if (EmailComboBox.ItemsSource == null)
                                    EmailComboBox.ItemsSource = emailItems;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading contact list: {ex.Message}", "Error",
                               MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void AddClientButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Validate database selection
                if (string.IsNullOrEmpty(selectedDbPath))
                {
                    MessageBox.Show("Please select a database first.", "Database Not Selected",
                                  MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Validate client name input
                string clientName;
                if (NewClientCheckBox.IsChecked == true)
                {
                    clientName = ClientNameTextBox.Text?.Trim();
                    if (string.IsNullOrWhiteSpace(clientName))
                    {
                        MessageBox.Show("Client Name is required for new client.", "Validation Error",
                                      MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }
                }
                else
                {
                    var selectedClient = ClientComboBox.SelectedItem as Client;
                    if (selectedClient == null)
                    {
                        MessageBox.Show("Please select a client from the list to update.", "Validation Error",
                                      MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }
                    clientName = selectedClient.ClientName?.Trim();
                }

                // Get contact information based on UI state
                string contactName, phone, email;

                if (ContactNameComboBox.Visibility == Visibility.Visible && ContactNameComboBox.SelectedItem is Contact selectedContact)
                {
                    // Using selected contact from combobox
                    contactName = selectedContact.Name;
                    phone = PhoneTextBox.Text?.Trim() ?? "";
                    email = EmailTextBox.Text?.Trim() ?? "";
                }
                else
                {
                    // Using manually entered contact info
                    contactName = ContactNameTextBox.Text?.Trim() ?? "";
                    phone = PhoneTextBox.Text?.Trim() ?? "";
                    email = EmailTextBox.Text?.Trim() ?? "";
                }

                // Get other field values with null checks
                string address = AddressTextBox.Text?.Trim() ?? "";
                string postalCode = PostalCodeTextBox.Text?.Trim() ?? "";
                string city = CityTextBox.Text?.Trim() ?? "";
                string position = PositionTextBox.Text?.Trim() ?? "";

                // Validate contact information
                if (string.IsNullOrWhiteSpace(contactName) && !string.IsNullOrWhiteSpace(phone + email))
                {
                    MessageBox.Show("Contact name is required when phone or email is provided.",
                                  "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Ensure database directory exists
                string directory = Path.GetDirectoryName(selectedDbPath);
                if (!Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                // Create database if it doesn't exist
                if (!File.Exists(selectedDbPath))
                {
                    SQLiteConnection.CreateFile(selectedDbPath);
                }

                using (var conn = new SQLiteConnection($"Data Source={selectedDbPath};Version=3;"))
                {
                    conn.Open();

                    try
                    {
                        // Create Clients table if not exists
                        using (var cmd = new SQLiteCommand(@"
                    CREATE TABLE IF NOT EXISTS Clients (
                        Id INTEGER PRIMARY KEY AUTOINCREMENT,
                        ClientName TEXT NOT NULL UNIQUE COLLATE NOCASE,
                        Address TEXT,
                        PostalCode TEXT,
                        City TEXT,
                        Position TEXT
                    );", conn))
                        {
                            cmd.ExecuteNonQuery();
                        }

                        // Create Contact table if not exists
                        using (var cmd = new SQLiteCommand(@"
                    CREATE TABLE IF NOT EXISTS Contact (
                        Id INTEGER PRIMARY KEY AUTOINCREMENT,
                        ClientName TEXT NOT NULL COLLATE NOCASE,
                        ContactName TEXT NOT NULL COLLATE NOCASE,
                        Telephone TEXT,
                        Email TEXT,
                        FOREIGN KEY(ClientName) REFERENCES Clients(ClientName) ON DELETE CASCADE,
                        UNIQUE(ClientName, ContactName)
                    );", conn))
                        {
                            cmd.ExecuteNonQuery();
                        }

                        // Check if client exists
                        bool clientExists;
                        using (var checkCmd = new SQLiteCommand(
                            "SELECT COUNT(*) FROM Clients WHERE ClientName = @ClientName COLLATE NOCASE",
                            conn))
                        {
                            checkCmd.Parameters.AddWithValue("@ClientName", clientName);
                            clientExists = Convert.ToInt64(checkCmd.ExecuteScalar()) > 0;
                        }

                        if (NewClientCheckBox.IsChecked == true)
                        {
                            // Add new client
                            if (clientExists)
                            {
                                MessageBox.Show("Client already exists. Please use Update instead.",
                                              "Duplicate Entry", MessageBoxButton.OK, MessageBoxImage.Warning);
                                return;
                            }

                            // Insert client
                            using (var insertCmd = new SQLiteCommand(@"
                        INSERT INTO Clients (ClientName, Address, PostalCode, City, Position)
                        VALUES (@ClientName, @Address, @PostalCode, @City, @Position);",
                                conn))
                            {
                                insertCmd.Parameters.AddWithValue("@ClientName", clientName);
                                insertCmd.Parameters.AddWithValue("@Address", address);
                                insertCmd.Parameters.AddWithValue("@PostalCode", postalCode);
                                insertCmd.Parameters.AddWithValue("@City", city);
                                insertCmd.Parameters.AddWithValue("@Position", position);
                                insertCmd.ExecuteNonQuery();
                            }

                            // Insert contact if provided
                            if (!string.IsNullOrWhiteSpace(contactName))
                            {
                                InsertOrUpdateContact(conn, clientName, contactName, phone, email);
                            }

                            MessageBox.Show("New client added successfully.", "Success",
                                          MessageBoxButton.OK, MessageBoxImage.Information);
                        }
                        else
                        {
                            // Update existing client
                            if (!clientExists)
                            {
                                MessageBox.Show("Client not found. Cannot update.", "Update Error",
                                              MessageBoxButton.OK, MessageBoxImage.Warning);
                                return;
                            }

                            // Update client info
                            using (var updateCmd = new SQLiteCommand(@"
                        UPDATE Clients SET
                            Address = @Address,
                            PostalCode = @PostalCode,
                            City = @City,
                            Position = @Position
                        WHERE ClientName = @ClientName COLLATE NOCASE;",
                                conn))
                            {
                                updateCmd.Parameters.AddWithValue("@ClientName", clientName);
                                updateCmd.Parameters.AddWithValue("@Address", address);
                                updateCmd.Parameters.AddWithValue("@PostalCode", postalCode);
                                updateCmd.Parameters.AddWithValue("@City", city);
                                updateCmd.Parameters.AddWithValue("@Position", position);
                                updateCmd.ExecuteNonQuery();
                            }

                            // Handle contact update only if contact is selected from combobox
                            if (ContactNameComboBox.Visibility == Visibility.Visible &&
                                ContactNameComboBox.SelectedItem is Contact)
                            {
                                // Get current values from database
                                string checkQuery = @"
                            SELECT Telephone, Email FROM Contact 
                            WHERE ClientName = @ClientName COLLATE NOCASE
                            AND ContactName = @ContactName COLLATE NOCASE";

                                string currentPhone = null;
                                string currentEmail = null;
                                bool contactExists = false;

                                using (SQLiteCommand checkCmd = new SQLiteCommand(checkQuery, conn))
                                {
                                    checkCmd.Parameters.AddWithValue("@ClientName", clientName);
                                    checkCmd.Parameters.AddWithValue("@ContactName", contactName);

                                    using (SQLiteDataReader reader = checkCmd.ExecuteReader())
                                    {
                                        if (reader.Read())
                                        {
                                            contactExists = true;
                                            currentPhone = reader["Telephone"] as string;
                                            currentEmail = reader["Email"] as string;
                                        }
                                    }
                                }

                                if (!contactExists)
                                {
                                    MessageBox.Show("The selected contact doesn't exist in the database.", "Update Error",
                                                  MessageBoxButton.OK, MessageBoxImage.Warning);
                                    return;
                                }

                                // Check if values are different
                                bool phoneChanged = (currentPhone ?? "") != phone;
                                bool emailChanged = (currentEmail ?? "") != email;

                                if (!phoneChanged && !emailChanged)
                                {
                                    MessageBox.Show("No changes detected in phone or email.", "Update Info",
                                                  MessageBoxButton.OK, MessageBoxImage.Information);
                                    ClearClientFields();
                                    return;
                                }

                                // Only update the fields that have changed
                                List<string> updates = new List<string>();
                                if (phoneChanged) updates.Add("Telephone = @Telephone");
                                if (emailChanged) updates.Add("Email = @Email");

                                if (updates.Count > 0)
                                {
                                    string updateQuery = $@"
                                UPDATE Contact SET
                                    {string.Join(", ", updates)}
                                WHERE ClientName = @ClientName COLLATE NOCASE
                                AND ContactName = @ContactName COLLATE NOCASE";

                                    using (SQLiteCommand updateCmd = new SQLiteCommand(updateQuery, conn))
                                    {
                                        updateCmd.Parameters.AddWithValue("@ClientName", clientName);
                                        updateCmd.Parameters.AddWithValue("@ContactName", contactName);

                                        if (phoneChanged)
                                            updateCmd.Parameters.AddWithValue("@Telephone", string.IsNullOrWhiteSpace(phone) ? DBNull.Value : (object)phone);

                                        if (emailChanged)
                                            updateCmd.Parameters.AddWithValue("@Email", string.IsNullOrWhiteSpace(email) ? DBNull.Value : (object)email);

                                        int rowsAffected = updateCmd.ExecuteNonQuery();

                                        if (rowsAffected > 0)
                                        {
                                            MessageBox.Show("Contact information updated successfully.", "Update Success",
                                                          MessageBoxButton.OK, MessageBoxImage.Information);

                                            // Refresh the contact list to show updated values
                                            RefreshComboBoxItems(ContactNameComboBox, "Contact");
                                        }
                                        else
                                        {
                                            MessageBox.Show("No changes were made to the contact.", "Update Info",
                                                          MessageBoxButton.OK, MessageBoxImage.Information);
                                        }
                                    }
                                }
                            }
                            else if (!string.IsNullOrWhiteSpace(contactName))
                            {
                                // For manually entered contacts (not selected from combobox)
                                InsertOrUpdateContact(conn, clientName, contactName, phone, email);
                            }

                            MessageBox.Show("Client updated successfully.", "Update Success",
                                          MessageBoxButton.OK, MessageBoxImage.Information);
                        }

                        // Refresh UI
                        LoadClients();
                        ClearClientFields();
                        NewClientCheckBox.IsChecked = false;
                        ClientComboBox.SelectedItem = null;
                    }
                    catch (SQLiteException sqlEx)
                    {
                        MessageBox.Show($"Database error: {sqlEx.Message}\n\nError code: {sqlEx.ErrorCode}",
                                      "Database Error", MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Error saving client: {ex.Message}", "Error",
                                      MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Unexpected error: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void InsertOrUpdateContact(SQLiteConnection conn, string clientName, string contactName, string phone, string email)
        {
            try
            {
                // Check if contact exists using case-insensitive comparison
                string checkQuery = @"
            SELECT COUNT(*) FROM Contact 
            WHERE ClientName = @ClientName COLLATE NOCASE
            AND ContactName = @ContactName COLLATE NOCASE";

                using (SQLiteCommand checkCmd = new SQLiteCommand(checkQuery, conn))
                {
                    checkCmd.Parameters.AddWithValue("@ClientName", clientName);
                    checkCmd.Parameters.AddWithValue("@ContactName", contactName);

                    long contactExists = (long)checkCmd.ExecuteScalar();

                    if (contactExists > 0)
                    {
                        // Contact exists - perform update
                        string updateQuery = @"
                    UPDATE Contact SET
                        Telephone = @Telephone,
                        Email = @Email
                    WHERE ClientName = @ClientName COLLATE NOCASE
                    AND ContactName = @ContactName COLLATE NOCASE";

                        using (SQLiteCommand updateCmd = new SQLiteCommand(updateQuery, conn))
                        {
                            updateCmd.Parameters.AddWithValue("@ClientName", clientName);
                            updateCmd.Parameters.AddWithValue("@ContactName", contactName);
                            updateCmd.Parameters.AddWithValue("@Telephone", string.IsNullOrWhiteSpace(phone) ? DBNull.Value : (object)phone);
                            updateCmd.Parameters.AddWithValue("@Email", string.IsNullOrWhiteSpace(email) ? DBNull.Value : (object)email);

                            updateCmd.ExecuteNonQuery();
                        }
                    }
                    else
                    {
                        // Contact doesn't exist - perform insert
                        string insertQuery = @"
                    INSERT INTO Contact (ClientName, ContactName, Telephone, Email)
                    VALUES (@ClientName, @ContactName, @Telephone, @Email)";

                        using (SQLiteCommand insertCmd = new SQLiteCommand(insertQuery, conn))
                        {
                            insertCmd.Parameters.AddWithValue("@ClientName", clientName);
                            insertCmd.Parameters.AddWithValue("@ContactName", contactName);
                            insertCmd.Parameters.AddWithValue("@Telephone", string.IsNullOrWhiteSpace(phone) ? DBNull.Value : (object)phone);
                            insertCmd.Parameters.AddWithValue("@Email", string.IsNullOrWhiteSpace(email) ? DBNull.Value : (object)email);

                            insertCmd.ExecuteNonQuery();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error updating contact: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
                throw;
            }
        }

        // Helper method to add parameters
        private void AddClientParameters(SQLiteCommand cmd, string clientName, string address,
                                       string postalCode, string city, string contact,
                                       string phone, string email, string position)
        {
            cmd.Parameters.AddWithValue("@ClientName", clientName);
            cmd.Parameters.AddWithValue("@Address", address);
            cmd.Parameters.AddWithValue("@PostalCode", postalCode);
            cmd.Parameters.AddWithValue("@City", city);
            cmd.Parameters.AddWithValue("@Contact", contact);
            cmd.Parameters.AddWithValue("@Phone", phone);
            cmd.Parameters.AddWithValue("@Email", email);
            cmd.Parameters.AddWithValue("@Position", position);
        }
        private void AddContactButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var selectedClient = ClientComboBox.SelectedItem as Client;
                if (selectedClient == null)
                {
                    MessageBox.Show("Please select a client first.", "Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                var inputDialog = new Window
                {
                    Title = "Add New Contact",
                    Width = 300,
                    Height = 250,
                    WindowStartupLocation = WindowStartupLocation.CenterOwner,
                    Owner = this
                };

                var stackPanel = new StackPanel { Margin = new Thickness(10) };

                var nameLabel = new TextBlock { Text = "Contact Name:" };
                var nameTextBox = new TextBox { Margin = new Thickness(0, 0, 0, 10) };

                var phoneLabel = new TextBlock { Text = "Phone Number:" };
                var phoneTextBox = new TextBox { Margin = new Thickness(0, 0, 0, 10) };

                var emailLabel = new TextBlock { Text = "Email Address:" };
                var emailTextBox = new TextBox { Margin = new Thickness(0, 0, 0, 10) };

                var buttonPanel = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = System.Windows.HorizontalAlignment.Right };
                var submitButton = new Button { Content = "Save", Width = 80, Margin = new Thickness(0, 0, 10, 0) };
                var cancelButton = new Button { Content = "Cancel", Width = 80 };

                stackPanel.Children.Add(nameLabel);
                stackPanel.Children.Add(nameTextBox);
                stackPanel.Children.Add(phoneLabel);
                stackPanel.Children.Add(phoneTextBox);
                stackPanel.Children.Add(emailLabel);
                stackPanel.Children.Add(emailTextBox);
                buttonPanel.Children.Add(submitButton);
                buttonPanel.Children.Add(cancelButton);
                stackPanel.Children.Add(buttonPanel);

                inputDialog.Content = stackPanel;
                nameTextBox.Focus();

                submitButton.Click += (s, args) =>
                {
                    if (string.IsNullOrWhiteSpace(nameTextBox.Text))
                    {
                        MessageBox.Show("Please enter a contact name.", "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }

                    SaveNewContact(
                        selectedClient.ClientName,
                        nameTextBox.Text.Trim(),
                        phoneTextBox.Text.Trim(),
                        emailTextBox.Text.Trim()
                    );

                    inputDialog.DialogResult = true;
                    inputDialog.Close();
                };

                cancelButton.Click += (s, args) =>
                {
                    inputDialog.DialogResult = false;
                    inputDialog.Close();
                };

                if (inputDialog.ShowDialog() == true)
                {
                    LoadClientDetails(selectedClient.Id);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error in add contact: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void SaveNewContact(string clientName, string contactName, string phone, string email)
        {
            try
            {
                string dbPath = selectedDbPath;
                string connString = $"Data Source={dbPath};Version=3;";

                using (var conn = new SQLiteConnection(connString))
                {
                    conn.Open();

                    string query = @"INSERT INTO Contact (ClientName, ContactName, Telephone, Email)
                         VALUES (@ClientName, @ContactName, @Telephone, @Email)";

                    using (var cmd = new SQLiteCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@ClientName", clientName);
                        cmd.Parameters.AddWithValue("@ContactName", contactName);
                        cmd.Parameters.AddWithValue("@Telephone", phone);
                        cmd.Parameters.AddWithValue("@Email", email);
                        cmd.ExecuteNonQuery();
                    }
                }

                MessageBox.Show("Contact added successfully!", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saving contact: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private string AppendValue(string existingValues, string newValue)
        {
            if (string.IsNullOrWhiteSpace(existingValues))
            {
                return newValue;
            }

            if (string.IsNullOrWhiteSpace(newValue))
            {
                return existingValues;
            }

            return $"{existingValues},{newValue}";
        }

        private void BrowseButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                OpenFileDialog openFileDialog = new OpenFileDialog
                {
                    Title = "Select SQLite Database",
                    Filter = "SQLite DB Files (*.db)|*.db|All Files (*.*)|*.*",
                    // Start in application directory if default path is invalid
                    InitialDirectory = Directory.Exists(Path.GetDirectoryName(selectedDbPath))
                        ? Path.GetDirectoryName(selectedDbPath)
                        : AppDomain.CurrentDomain.BaseDirectory
                };

                //    if (openFileDialog.ShowDialog() == true)
                //    {
                //        string filePath = openFileDialog.FileName;
                //        string directory = Path.GetDirectoryName(filePath);

                //        if (!Directory.Exists(directory))
                //        {
                //            MessageBox.Show("The selected directory does not exist.",
                //                           "Invalid Directory",
                //                           MessageBoxButton.OK,
                //                           MessageBoxImage.Warning);
                //            return;
                //        }

                //        // Save the new path
                //        string appDirectory = AppDomain.CurrentDomain.BaseDirectory;
                //        string txtFilePath = Path.Combine(appDirectory, "SelectedDatabasePath.txt");
                //        File.WriteAllText(txtFilePath, filePath);

                //        // Reload with new path
                //        selectedDbPath = filePath;
                //        InitializeDatabaseConnection();
                //    }
                //}
                //catch (Exception ex)
                //{
                //    MessageBox.Show($"Error browsing for database: {ex.Message}",
                //                  "Error",
                //                  MessageBoxButton.OK,
                //                  MessageBoxImage.Error);
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error browsing for database: {ex.Message}",
                              "Error",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);

            }
        }
        private void SearchTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            try
            {
                string searchText = SearchTextBox.Text.Trim();

                if (string.IsNullOrEmpty(searchText))
                {
                    // If search box is empty, show all projects
                    LoadProjectsForClient(ClientComboBox.SelectedItem?.ToString());
                    return;
                }

                if (ClientComboBox.SelectedItem == null)
                {
                    return;
                }

                string clientName = (ClientComboBox.SelectedItem as Client)?.ClientName;
                if (string.IsNullOrEmpty(clientName))
                {
                    return;
                }

                string dbPath = selectedDbPath;
                string connectionString = $"Data Source={dbPath};Version=3;";

                List<Project> filteredProjects = new List<Project>();

                using (var connection = new SQLiteConnection(connectionString))
                {
                    connection.Open();

                    // Use LIKE with wildcards to search for projects containing the search text
                    string query = "SELECT ProjectName FROM Project " +
                                  "WHERE ClientName = @ClientName " +
                                  "AND ProjectName LIKE @SearchText " +
                                  "ORDER BY ProjectName;";

                    using (var cmd = new SQLiteCommand(query, connection))
                    {
                        cmd.Parameters.AddWithValue("@ClientName", clientName);
                        cmd.Parameters.AddWithValue("@SearchText", $"%{searchText}%");

                        using (var reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                filteredProjects.Add(new Project
                                {
                                    ProjectName = reader["ProjectName"].ToString()
                                });
                            }
                        }
                    }
                }

                // Update the ProjectComboBox with filtered results
                ProjectComboBox.ItemsSource = filteredProjects;
                ProjectComboBox.DisplayMemberPath = "ProjectName";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error searching projects: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void CopySearchButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Create a mapping of source controls to destination textboxes
                var fieldMappings = new List<(object Source, TextBox Destination)>
        {
            (AddressTextBox, AddressTextBox1),
            (PhoneTextBox, ProjectPhoneTextBox),
            (EmailTextBox, ProjectEmailTextBox),
            (CityTextBox, ProjectCityTextBox),
            (PostalCodeTextBox, ProjectPostalCodeTextBox)
        };

                // Handle ContactNameComboBox separately
                if (ContactNameComboBox.SelectedItem is Contact selectedContact)
                {
                    ProjectContactTextBox.Text = selectedContact.Name;
                }
                else if (!string.IsNullOrEmpty(ContactNameTextBox.Text))
                {
                    ProjectContactTextBox.Text = ContactNameTextBox.Text;
                }

                // Copy each field from the mappings
                foreach (var (source, destination) in fieldMappings)
                {
                    if (source is TextBox sourceTextBox)
                    {
                        destination.Text = sourceTextBox.Text;
                    }
                }

                // Show a temporary tooltip confirmation
                var toolTip = new ToolTip
                {
                    Content = "Client data copied to project!",
                    StaysOpen = false,
                    IsOpen = true,
                    PlacementTarget = CopySearchButton,
                    Placement = PlacementMode.Bottom
                };
                ToolTipService.SetShowDuration(toolTip, 2000);
                CopySearchButton.ToolTip = toolTip;
                toolTip.IsOpen = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Failed to copy data: {ex.Message}",
                              "Error",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
            }
        }

        private void Button_Click(object sender, RoutedEventArgs e)
        {


        }
    }
}
