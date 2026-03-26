using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using MessageBox = System.Windows.MessageBox;
using Application = System.Windows.Application;
using UserControl = System.Windows.Controls.UserControl;

using ComboBox = System.Windows.Controls.ComboBox;
using CheckBox = System.Windows.Controls.CheckBox;
using TextBox = System.Windows.Controls.TextBox;
using Button = System.Windows.Controls.Button;
using Orientation = System.Windows.Controls.Orientation;
using OpenFileDialog = System.Windows.Forms.OpenFileDialog;
namespace French
{
    public partial class Information : UserControl
    {
        private static string _selectedDbPath;
        private const string ConnectionString = "Data Source={0};Version=3;";
        private string filePath = "SelectedCheckbox.txt";
        public static string SelectedDbPath
        {
            get
            {
                if (string.IsNullOrEmpty(_selectedDbPath))
                {
                    string dbFileName = "NewDatabase.db";
                    _selectedDbPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, dbFileName);

                    if (!File.Exists(_selectedDbPath))
                    {
                        SQLiteConnection.CreateFile(_selectedDbPath);
                    }
                }
                return _selectedDbPath;
            }
        }

        public Information()
        {
            InitializeComponent();
            SetDatabasePath();
            CreateDatabaseTables();
            InitializeComboBoxes();
            this.Loaded += (s, e) =>
            {
                MaitreOuvrageRadioButton.Checked += MaitreOuvrageRadioButton_Checked;
            };
        }

        private SQLiteConnection GetConnection()
        {
            return new SQLiteConnection(string.Format(ConnectionString, SelectedDbPath));
        }

        private void SetDatabasePath()
        {
            if (!File.Exists(SelectedDbPath))
            {
                MessageBox.Show($"Database will be created at {SelectedDbPath}", "Info",
                               MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }

        private void CreateDatabaseTables()
        {
            try
            {
                if (!File.Exists(SelectedDbPath))
                {
                    SQLiteConnection.CreateFile(SelectedDbPath);
                }

                using (var connection = GetConnection())
                {
                    connection.Open();

                    string createClientsTable = @"
CREATE TABLE IF NOT EXISTS Clients (
    Id INTEGER PRIMARY KEY AUTOINCREMENT,
    ClientName TEXT NOT NULL,
    Address TEXT,
    PostalCode TEXT,
    City TEXT,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP
);";

                    string createContactsTable = @"
CREATE TABLE IF NOT EXISTS Contacts (
    Id INTEGER PRIMARY KEY AUTOINCREMENT,
    ClientName TEXT NOT NULL,
    ContactName TEXT NOT NULL,
    Phone TEXT,
    Email TEXT,
    Position TEXT,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP,
    UNIQUE (ClientName, ContactName)
);
";


                    string createProjectsTable = @"
CREATE TABLE IF NOT EXISTS Projects (
    Id INTEGER PRIMARY KEY AUTOINCREMENT,
    ProjectName TEXT NOT NULL,
    ClientName TEXT NOT NULL,
    Address TEXT,
    City TEXT,
    PostalCode TEXT,
    ProjectType TEXT,
    Category TEXT,
    StartDate DATETIME,
    EndDate DATETIME,   
    Work TEXT,
    Affairs TEXT,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP
);";

                    string createProjectContactsTable = @"
CREATE TABLE IF NOT EXISTS ProjectContacts (
    Id INTEGER PRIMARY KEY AUTOINCREMENT,
    ClientName TEXT NOT NULL,
    ProjectName TEXT NOT NULL,
    ContactName TEXT NOT NULL,
    Phone TEXT,
    Email TEXT,
    Position TEXT,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP
    
);";
                    string createProjectCategoriesTable = @"
        CREATE TABLE IF NOT EXISTS ProjectCategories (
            Id INTEGER PRIMARY KEY AUTOINCREMENT,
            ProjectName TEXT NOT NULL,
            ClientName TEXT NOT NULL,
            ERP BOOLEAN NOT NULL DEFAULT 0,
            ERT BOOLEAN NOT NULL DEFAULT 0,
            IGH BOOLEAN NOT NULL DEFAULT 0,
            Habitation BOOLEAN NOT NULL DEFAULT 0,
            ICPE BOOLEAN NOT NULL DEFAULT 0,
            Installation BOOLEAN NOT NULL DEFAULT 0,
            Extension BOOLEAN NOT NULL DEFAULT 0,
            Modification BOOLEAN NOT NULL DEFAULT 0
        );";

                    // Controller table without foreign key
                    string createControllerTable = @"
CREATE TABLE IF NOT EXISTS Controller (
    Id INTEGER PRIMARY KEY AUTOINCREMENT,
    Company TEXT UNIQUE NOT NULL,  -- Added UNIQUE constraint
    LastName TEXT NOT NULL,
    FirstName TEXT NOT NULL,
    Phone TEXT,
    Email TEXT,
    Address TEXT,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP
);";

                    // Manager table without foreign key
                    string createManagerTable = @"
CREATE TABLE IF NOT EXISTS Manager (
    Id INTEGER PRIMARY KEY AUTOINCREMENT,
    Company TEXT UNIQUE NOT NULL,  -- Added UNIQUE constraint
    LastName TEXT NOT NULL,
    FirstName TEXT NOT NULL,
    Phone TEXT,
    Email TEXT,
    Address TEXT,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP
);";
                    string createMissionsTable = @"
CREATE TABLE IF NOT EXISTS Missions (
    Id INTEGER PRIMARY KEY AUTOINCREMENT,
    ProjectName TEXT NOT NULL,
    ClientName TEXT NOT NULL,
    MissionType TEXT NOT NULL,
    Amount REAL DEFAULT 0,
    Hours INTEGER DEFAULT 0,
    AmendmentAmount REAL DEFAULT 0,
    FinalAmount REAL DEFAULT 0,
    PlannedHours INTEGER DEFAULT 0,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP

);";

                    string createMissionsIndex = @"
CREATE INDEX IF NOT EXISTS idx_missions_project ON Missions(ProjectName);
CREATE INDEX IF NOT EXISTS idx_missions_client ON Missions(ClientName);";
                    string createFileNumbersTable = @"
CREATE TABLE IF NOT EXISTS FileNumbers (
    Id INTEGER PRIMARY KEY AUTOINCREMENT,
    ClientName TEXT NOT NULL,
    ProjectName TEXT NOT NULL,
    FileNumber TEXT NOT NULL,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(ClientName, ProjectName) ON CONFLICT REPLACE
);";
                    using (var command = new SQLiteCommand(connection))
                    {
                        command.CommandText = createClientsTable;
                        command.ExecuteNonQuery();

                        command.CommandText = createContactsTable;
                        command.ExecuteNonQuery();
                        command.CommandText = createProjectContactsTable;
                        command.ExecuteNonQuery();
                        command.CommandText = createManagerTable;
                        command.ExecuteNonQuery();
                        command.CommandText = createControllerTable;
                        command.ExecuteNonQuery();
                        command.CommandText = createProjectsTable;
                        command.ExecuteNonQuery();

                        // Add Affairs column if it does not exist (for existing databases)
                        try
                        {
                            command.CommandText = "ALTER TABLE Projects ADD COLUMN Affairs TEXT;";
                            command.ExecuteNonQuery();
                        }
                        catch (SQLiteException)
                        {
                            // Column already exists, ignore
                        }
                        command.CommandText = createProjectCategoriesTable;
                        command.ExecuteNonQuery();
                        command.CommandText = createMissionsTable;
                        command.ExecuteNonQuery();
                        command.CommandText = createFileNumbersTable;
                        command.ExecuteNonQuery();
                        command.CommandText = @"
                        CREATE INDEX IF NOT EXISTS idx_clients_name ON Clients(ClientName);
                        CREATE INDEX IF NOT EXISTS idx_contacts_client ON Contacts(ClientName);
                        CREATE INDEX IF NOT EXISTS idx_projects_name ON Projects(ProjectName);
    CREATE INDEX IF NOT EXISTS idx_missions_project ON Missions(ProjectName);
    CREATE INDEX IF NOT EXISTS idx_missions_client ON Missions(ClientName);";
                        command.ExecuteNonQuery();
                    }
                }

                LoadClientComboBox();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error creating database tables: {ex.Message}", "Error",
                               MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }


        private async Task SaveControllerAsync(SQLiteConnection connection)
        {
            string company = ControllerCompanyComboBox.Visibility == Visibility.Visible
                ? ControllerCompanyComboBox.SelectedItem?.ToString()
                : ControllerTextBox.Text;

            if (string.IsNullOrEmpty(company)) return;

            string insertQuery = @"
INSERT OR REPLACE INTO Controller (
    Company, LastName, FirstName, 
    Phone, Email, Address
) VALUES (
    @Company, @LastName, @FirstName, 
    @Phone, @Email, @Address
)";

            using (var command = new SQLiteCommand(insertQuery, connection))
            {
                command.Parameters.AddWithValue("@Company", company);
                command.Parameters.AddWithValue("@LastName", ControllerLastNameTextBox.Text);
                command.Parameters.AddWithValue("@FirstName", ControllerFirstNameTextBox.Text);
                command.Parameters.AddWithValue("@Phone", ControllerPhoneTextBox.Text);
                command.Parameters.AddWithValue("@Email", ControllerEmailTextBox.Text);
                command.Parameters.AddWithValue("@Address", ControllerAddressTextBox.Text);

                await command.ExecuteNonQueryAsync();
            }
        }

        private async Task SaveManagerAsync(SQLiteConnection connection)
        {
            string company = ManagerCompanyComboBox.Visibility == Visibility.Visible
                ? ManagerCompanyComboBox.SelectedItem?.ToString()
                : ManagerCompanyTextBox.Text;

            if (string.IsNullOrEmpty(company)) return;

            string insertQuery = @"
INSERT OR REPLACE INTO Manager (
    Company, LastName, FirstName, 
    Phone, Email, Address
) VALUES (
    @Company, @LastName, @FirstName, 
    @Phone, @Email, @Address
)";

            using (var command = new SQLiteCommand(insertQuery, connection))
            {
                command.Parameters.AddWithValue("@Company", company);
                command.Parameters.AddWithValue("@LastName", ManagerLastNameTextBox.Text);
                command.Parameters.AddWithValue("@FirstName", ManagerFirstNameTextBox.Text);
                command.Parameters.AddWithValue("@Phone", ManagerPhoneTextBox.Text);
                command.Parameters.AddWithValue("@Email", ManagerEmailTextBox.Text);
                command.Parameters.AddWithValue("@Address", ManagerAddressTextBox.Text);

                await command.ExecuteNonQueryAsync();
            }
        }
        private async Task UpdateControllerAsync(SQLiteConnection connection)
        {
            if (ControllerCompanyComboBox.SelectedItem == null) return;

            string company = ControllerCompanyComboBox.SelectedItem.ToString();
            string updateQuery = @"
UPDATE Controller
SET LastName = @LastName,
    FirstName = @FirstName,
    Phone = @Phone,
    Email = @Email,
    Address = @Address,
    CreatedDate = CURRENT_TIMESTAMP
WHERE Company = @Company";

            using (var command = new SQLiteCommand(updateQuery, connection))
            {
                command.Parameters.AddWithValue("@Company", company);
                command.Parameters.AddWithValue("@LastName", ControllerLastNameTextBox.Text);
                command.Parameters.AddWithValue("@FirstName", ControllerFirstNameTextBox.Text);
                command.Parameters.AddWithValue("@Phone", ControllerPhoneTextBox.Text);
                command.Parameters.AddWithValue("@Email", ControllerEmailTextBox.Text);
                command.Parameters.AddWithValue("@Address", ControllerAddressTextBox.Text);

                int affectedRows = await command.ExecuteNonQueryAsync();

                if (affectedRows == 0)
                {
                    await SaveControllerAsync(connection);
                }
            }
        }

        private async Task UpdateManagerAsync(SQLiteConnection connection)
        {
            if (ManagerCompanyComboBox.SelectedItem == null) return;

            string company = ManagerCompanyComboBox.SelectedItem.ToString();

            string updateQuery = @"
        UPDATE Manager
        SET LastName = @LastName,
            FirstName = @FirstName,
            Phone = @Phone,
            Email = @Email,
            Address = @Address,
            CreatedDate = CURRENT_TIMESTAMP

        WHERE Company = @Company";

            using (var command = new SQLiteCommand(updateQuery, connection))
            {
                command.Parameters.AddWithValue("@Company", company);
                command.Parameters.AddWithValue("@LastName", ManagerLastNameTextBox.Text);
                command.Parameters.AddWithValue("@FirstName", ManagerFirstNameTextBox.Text);
                command.Parameters.AddWithValue("@Phone", ManagerPhoneTextBox.Text);
                command.Parameters.AddWithValue("@Email", ManagerEmailTextBox.Text);
                command.Parameters.AddWithValue("@Address", ManagerAddressTextBox.Text);

                int affectedRows = await command.ExecuteNonQueryAsync();

                if (affectedRows == 0)
                {
                    // If no record was updated, insert a new one
                    await SaveManagerAsync(connection);
                }
            }
        }

        private async Task LoadControllerAsync(string companyName)
        {
            try
            {
                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    using (var command = new SQLiteCommand(
                        @"SELECT Company, LastName, FirstName, Phone, Email, Address 
                FROM Controller 
                WHERE Company = @Company",
                        connection))
                    {
                        command.Parameters.AddWithValue("@Company", companyName);

                        using (var reader = await command.ExecuteReaderAsync())
                        {
                            bool hasData = await reader.ReadAsync();
                            var data = hasData ? new
                            {
                                Company = reader["Company"]?.ToString() ?? "",
                                LastName = reader["LastName"]?.ToString() ?? "",
                                FirstName = reader["FirstName"]?.ToString() ?? "",
                                Phone = reader["Phone"]?.ToString() ?? "",
                                Email = reader["Email"]?.ToString() ?? "",
                                Address = reader["Address"]?.ToString() ?? ""
                            } : null;

                            await Application.Current.Dispatcher.InvokeAsync(async () =>
                            {
                                if (hasData)
                                {
                                    ControllerTextBox.Text = data.Company;
                                    ControllerLastNameTextBox.Text = data.LastName;
                                    ControllerFirstNameTextBox.Text = data.FirstName;
                                    ControllerPhoneTextBox.Text = data.Phone;
                                    ControllerEmailTextBox.Text = data.Email;
                                    ControllerAddressTextBox.Text = data.Address;
                                }
                                else
                                {
                                    ControllerTextBox.Text = "";
                                    ControllerLastNameTextBox.Text = "";
                                    ControllerFirstNameTextBox.Text = "";
                                    ControllerPhoneTextBox.Text = "";
                                    ControllerEmailTextBox.Text = "";
                                    ControllerAddressTextBox.Text = "";
                                }
                            });
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading controller: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private async Task LoadManagerAsync(string companyName)
        {
            try
            {
                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    using (var command = new SQLiteCommand(
                        @"SELECT Company, LastName, FirstName, Phone, Email, Address 
                FROM Manager 
                WHERE Company = @Company",
                        connection))
                    {
                        command.Parameters.AddWithValue("@Company", companyName);

                        using (var reader = await command.ExecuteReaderAsync())
                        {
                            bool hasData = await reader.ReadAsync();
                            var data = hasData ? new
                            {
                                Company = reader["Company"]?.ToString() ?? "",
                                LastName = reader["LastName"]?.ToString() ?? "",
                                FirstName = reader["FirstName"]?.ToString() ?? "",
                                Phone = reader["Phone"]?.ToString() ?? "",
                                Email = reader["Email"]?.ToString() ?? "",
                                Address = reader["Address"]?.ToString() ?? ""
                            } : null;

                            await Application.Current.Dispatcher.InvokeAsync(async () =>
                            {
                                if (hasData)
                                {
                                    ManagerCompanyTextBox.Text = data.Company;
                                    ManagerLastNameTextBox.Text = data.LastName;
                                    ManagerFirstNameTextBox.Text = data.FirstName;
                                    ManagerPhoneTextBox.Text = data.Phone;
                                    ManagerEmailTextBox.Text = data.Email;
                                    ManagerAddressTextBox.Text = data.Address;
                                }
                                else
                                {
                                    ManagerCompanyTextBox.Text = "";
                                    ManagerLastNameTextBox.Text = "";
                                    ManagerFirstNameTextBox.Text = "";
                                    ManagerPhoneTextBox.Text = "";
                                    ManagerEmailTextBox.Text = "";
                                    ManagerAddressTextBox.Text = "";
                                }
                            });
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading manager: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private async Task SaveFileNumberAsync(SQLiteConnection connection, string clientName, string projectName, string fileNumber)
        {
            // First check if a record exists
            bool exists = await FileNumberExistsAsync(connection, clientName, projectName);

            if (exists)
            {
                // Update existing record
                string updateQuery = @"
        UPDATE FileNumbers 
        SET FileNumber = @FileNumber,
            CreatedDate = CURRENT_TIMESTAMP
        WHERE ClientName = @ClientName 
        AND ProjectName = @ProjectName";

                using (var command = new SQLiteCommand(updateQuery, connection))
                {
                    command.Parameters.AddWithValue("@ClientName", clientName);
                    command.Parameters.AddWithValue("@ProjectName", projectName);
                    command.Parameters.AddWithValue("@FileNumber", fileNumber);
                    await command.ExecuteNonQueryAsync();
                }
            }
            else
            {
                // Insert new record
                string insertQuery = @"
        INSERT INTO FileNumbers (ClientName, ProjectName, FileNumber)
        VALUES (@ClientName, @ProjectName, @FileNumber)";

                using (var command = new SQLiteCommand(insertQuery, connection))
                {
                    command.Parameters.AddWithValue("@ClientName", clientName);
                    command.Parameters.AddWithValue("@ProjectName", projectName);
                    command.Parameters.AddWithValue("@FileNumber", fileNumber);
                    await command.ExecuteNonQueryAsync();
                }
            }
        }

        private async Task<bool> FileNumberExistsAsync(SQLiteConnection connection, string clientName, string projectName)
        {
            string query = @"
    SELECT 1 FROM FileNumbers 
    WHERE ClientName = @ClientName 
    AND ProjectName = @ProjectName
    LIMIT 1";

            using (var command = new SQLiteCommand(query, connection))
            {
                command.Parameters.AddWithValue("@ClientName", clientName);
                command.Parameters.AddWithValue("@ProjectName", projectName);
                return (await command.ExecuteScalarAsync()) != null;
            }
        }

        private async Task<string> LoadFileNumberAsync(SQLiteConnection connection, string clientName, string projectName)
        {
            string query = "SELECT FileNumber FROM FileNumbers WHERE ClientName = @ClientName AND ProjectName = @ProjectName LIMIT 1";

            using (var command = new SQLiteCommand(query, connection))
            {
                command.Parameters.AddWithValue("@ClientName", clientName);
                command.Parameters.AddWithValue("@ProjectName", projectName);

                var result = await command.ExecuteScalarAsync();
                return result?.ToString() ?? string.Empty;
            }
        }
        private void ClearStakeHolderFields()
        {
            // Controller fields
            ControllerTextBox.Text = string.Empty;
            ControllerLastNameTextBox.Text = string.Empty;
            ControllerFirstNameTextBox.Text = string.Empty;
            ControllerPhoneTextBox.Text = string.Empty;
            ControllerEmailTextBox.Text = string.Empty;
            ControllerAddressTextBox.Text = string.Empty;
            // Manager fields
            ManagerCompanyTextBox.Text = string.Empty;
            ManagerAddressTextBox.Text = string.Empty;
            ManagerLastNameTextBox.Text = string.Empty;
            ManagerFirstNameTextBox.Text = string.Empty;
            ManagerPhoneTextBox.Text = string.Empty;
            ManagerEmailTextBox.Text = string.Empty;
        }
        private void ProjectTypeComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            // If nothing is selected, don't call SaveSelection()
            if (ProjectTypeComboBox.SelectedItem == null)
                return;

            // Call your save function
            SaveSelections();
        }

        private async void AddClientButton_Click(object sender, RoutedEventArgs e)
        {
            if (!ValidateClientInputs()) return;

            try
            {
                string clientName = NewClientCheckBox.IsChecked == true
                    ? ClientNameTextBox.Text
                    : ClientComboBox.SelectedItem?.ToString();

                string contactName = $"{ContactLastNameTextBox.Text} {ContactFirstNameTextBox.Text}".Trim();
                // Get the contact name from UI

                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    using (var transaction = connection.BeginTransaction())
                    {
                        try
                        {
                            if (NewClientCheckBox.IsChecked == true)
                            {
                                await InsertClientAsync(connection, clientName);
                            }
                            else
                            {
                                bool clientexist = await ClientExistsAsync(connection, clientName);
                                if (clientexist)
                                {
                                    await UpdateClientAsync(connection, clientName);
                                }
                                else
                                {
                                    await InsertClientAsync(connection, clientName);
                                }
                            }
                            // First check if contact already exists
                            bool contactExists = await ClientContactExistsAsync(connection, clientName, contactName);

                            if (contactExists)
                            {
                                // Update existing contact instead of inserting
                                await UpdateClientContactAsync(connection, clientName, contactName);
                            }
                            else
                            {
                                // Insert new contact
                                await InsertContactAsync(connection, clientName);
                            }

                            transaction.Commit();

                            await Application.Current.Dispatcher.InvokeAsync(() =>
                            {
                                MessageBox.Show(contactExists
                                    ? "Contact information updated successfully!"
                                    : "Client and contact information saved successfully!",
                                    "Success",
                                    MessageBoxButton.OK, MessageBoxImage.Information);

                                LoadContactsForSelectedClient();
                                ContactComboBox.Visibility = Visibility.Visible;
                                ContactComboPanel.Visibility = Visibility.Visible;
                                ContactFirstNamePanel.Visibility = Visibility.Collapsed;
                                ContactLastNamePanel.Visibility = Visibility.Collapsed;
                                string contactName = $"{ContactLastNameTextBox.Text} {ContactFirstNameTextBox.Text}".Trim();

                                //ClearClientFields();
                                using (var connection = GetConnection())
                                {
                                    connection.Open();

                                    string query = "SELECT ContactName FROM Contacts WHERE ClientName = @ClientName AND ContactName = @ContactName LIMIT 1";
                                    using (var command = new SQLiteCommand(query, connection))
                                    {
                                        command.Parameters.AddWithValue("@ClientName", ClientComboBox.SelectedItem?.ToString());
                                        command.Parameters.AddWithValue("@ContactName", contactName);

                                        var result = command.ExecuteScalar();
                                        if (result != null)
                                        {
                                            string savedContact = result.ToString();
                                            if (ContactComboBox.Items.Contains(savedContact))
                                            {
                                                ContactComboBox.SelectedItem = savedContact;
                                            }
                                        }
                                    }
                                }
                                if (NewClientCheckBox.IsChecked == true)
                                {
                                    NewClientCheckBox.IsChecked = false;
                                }
                                LoadClientComboBox();
                            });
                        }
                        catch (Exception ex)
                        {
                            transaction.Rollback();
                            MessageBox.Show($"Error saving client data: {ex.Message}", "Error",
                                        MessageBoxButton.OK, MessageBoxImage.Error);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saving client data: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // Helper method to check if contact exists
        private async Task<bool> ClientContactExistsAsync(SQLiteConnection connection, string clientName, string contactName)
        {
            string query = "SELECT 1 FROM Contacts WHERE ClientName = @ClientName AND ContactName = @ContactName";
            using (var command = new SQLiteCommand(query, connection))
            {
                command.Parameters.AddWithValue("@ClientName", clientName);
                command.Parameters.AddWithValue("@ContactName", contactName);
                var result = await command.ExecuteScalarAsync();
                return result != null;
            }
        }

        // Method to update existing contact
        private async Task UpdateClientContactAsync(SQLiteConnection connection, string clientName, string contactName)
        {
            string query = @"
        UPDATE Contacts 
        SET Phone = @Phone,
            Email = @Email,
            Position = @Position
        WHERE ClientName = @ClientName AND ContactName = @ContactName";

            using (var command = new SQLiteCommand(query, connection))
            {
                command.Parameters.AddWithValue("@ClientName", clientName);
                command.Parameters.AddWithValue("@ContactName", contactName);
                command.Parameters.AddWithValue("@Phone", PhoneTextBox.Text);
                command.Parameters.AddWithValue("@Email", EmailTextBox.Text);
                command.Parameters.AddWithValue("@Position", PositionTextBox.Text);

                await command.ExecuteNonQueryAsync();
            }
        }
        private async Task<bool> ClientExistsAsync(SQLiteConnection connection, string clientName)
        {
            string query = "SELECT 1 FROM Clients WHERE ClientName = @ClientName";
            using (var command = new SQLiteCommand(query, connection))
            {
                command.Parameters.AddWithValue("@ClientName", clientName);
                var result = await command.ExecuteScalarAsync();
                return result != null;
            }
        }

        private async Task UpdateClientAsync(SQLiteConnection connection, string clientName)
        {
            string query = @"
    UPDATE Clients 
    SET Address = @Address,
        PostalCode = @PostalCode,
        City = @City
    WHERE ClientName = @ClientName";

            using (var command = new SQLiteCommand(query, connection))
            {
                command.Parameters.AddWithValue("@ClientName", clientName);
                command.Parameters.AddWithValue("@Address", AddressTextBox.Text);
                command.Parameters.AddWithValue("@PostalCode", PostalCodeTextBox.Text);
                command.Parameters.AddWithValue("@City", CityTextBox.Text);

                await command.ExecuteNonQueryAsync();
            }
        }


        private async Task InsertClientAsync(SQLiteConnection connection, string clientName)
        {
            string insertClient = @"
        INSERT INTO Clients (ClientName, Address, PostalCode, City)
        VALUES (@clientName, @address, @postalCode, @city)";

            using (var command = new SQLiteCommand(insertClient, connection))
            {
                command.Parameters.AddWithValue("@clientName", clientName);
                command.Parameters.AddWithValue("@address", AddressTextBox.Text);
                command.Parameters.AddWithValue("@postalCode", PostalCodeTextBox.Text);
                command.Parameters.AddWithValue("@city", CityTextBox.Text);
                await command.ExecuteNonQueryAsync();
            }
        }

        private async Task InsertContactAsync(SQLiteConnection connection, string clientName)
        {
            string contactName = $"{ContactLastNameTextBox.Text} {ContactFirstNameTextBox.Text}".Trim();

            string insertContact = @"
        INSERT INTO Contacts (ClientName, ContactName, Phone, Email, Position)
        VALUES (@clientName, @contactName, @phone, @email, @position)";

            using (var command = new SQLiteCommand(insertContact, connection))
            {
                command.Parameters.AddWithValue("@clientName", clientName);
                command.Parameters.AddWithValue("@contactName", contactName);
                command.Parameters.AddWithValue("@phone", PhoneTextBox.Text);
                command.Parameters.AddWithValue("@email", EmailTextBox.Text);
                command.Parameters.AddWithValue("@position", PositionTextBox.Text);
                await command.ExecuteNonQueryAsync();
            }
        }


        private bool ValidateClientInputs()
        {
            if (string.IsNullOrWhiteSpace(NewClientCheckBox.IsChecked == true ? ClientNameTextBox.Text : ClientComboBox.SelectedItem?.ToString()))
            {
                MessageBox.Show("Client name is required", "Validation Error",
                              MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }

            //if (NewClientCheckBox.IsChecked == true && string.IsNullOrWhiteSpace(ContactNameTextBox.Text))
            //{
            //    MessageBox.Show("Contact name is required for new clients", "Validation Error",
            //                  MessageBoxButton.OK, MessageBoxImage.Warning);
            //    return false;
            //}

            return true;
        }

        private async void AddProjectButton_Click(object sender, RoutedEventArgs e)
        {
            if (!ValidateProjectInputs()) return;

            try
            {
                string projectName = ProjectComboBox.Visibility == Visibility.Visible
                    ? ProjectComboBox.SelectedItem?.ToString()
                    : ProjectNameTextBox.Text;

                string clientName = ClientComboBox.SelectedItem?.ToString();
                string fileNumber = FileNumberTextBox.Text;

                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    using (var transaction = connection.BeginTransaction())
                    {
                        try
                        {
                            bool projectExists = await ProjectExistsAsync(connection, projectName, clientName);

                            if (projectExists)
                            {
                                await UpdateProjectAsync(connection, projectName, clientName);
                                await UpdateProjectCategoriesAsync(connection, projectName, clientName);

                                // Handle contact information
                                // Check if we should insert contact (either first OR last name has content)
                                bool hasFirstName = !string.IsNullOrWhiteSpace(ProjectContactFirstNameTextBox.Text);
                                bool hasLastName = !string.IsNullOrWhiteSpace(ProjectContactLastNameTextBox.Text);
                                bool shouldInsertContact = ProjectContactFirstNameTextBox.Visibility == Visibility.Visible &&
                                                          ProjectContactLastNameTextBox.Visibility == Visibility.Visible &&
                                                          (hasFirstName || hasLastName);

                                if (shouldInsertContact)
                                {
                                    await InsertProjectContactAsync(connection, projectName, clientName);
                                }
                                else if (ProjectContactComboBox.SelectedItem != null)
                                {
                                    await UpdateContactAsync(connection, projectName, clientName);
                                }
                            }
                            else
                            {
                                await InsertProjectAsync(connection, projectName, clientName);

                                if (ProjectContactFirstNameTextBox.Visibility == Visibility.Visible &&
                                    !string.IsNullOrWhiteSpace(ProjectContactFirstNameTextBox.Text) && ProjectContactLastNameTextBox.Visibility == Visibility.Visible &&
                                    !string.IsNullOrWhiteSpace(ProjectContactLastNameTextBox.Text))
                                {
                                    await InsertProjectContactAsync(connection, projectName, clientName);
                                }

                                await SaveProjectCategories(connection, projectName, clientName);
                            }

                            // Handle Manager - Save regardless of new/existing project
                            if (ManagerCompanyTextBox.Visibility == Visibility.Visible &&
                                !string.IsNullOrWhiteSpace(ManagerCompanyTextBox.Text))
                            {
                                // Save new manager from textbox
                                await SaveManagerAsync(connection);
                            }
                            else if (ManagerCompanyComboBox.SelectedItem != null)
                            {
                                // Update existing manager
                                await UpdateManagerAsync(connection);
                            }

                            // Handle Controller - Save regardless of new/existing project
                            if (ControllerTextBox.Visibility == Visibility.Visible &&
                                !string.IsNullOrWhiteSpace(ControllerTextBox.Text))
                            {
                                // Save new controller from textbox
                                await SaveControllerAsync(connection);
                            }
                            else if (ControllerCompanyComboBox.SelectedItem != null)
                            {
                                // Update existing controller
                                await UpdateControllerAsync(connection);
                            }

                            await SaveFileNumberAsync(connection, clientName, projectName, fileNumber);
                            SaveMissionDetails(connection, projectName, clientName);
                            await SaveLabelMissionAsync(connection, clientName, projectName);

                            transaction.Commit();

                            await Application.Current.Dispatcher.InvokeAsync(() =>
                            {
                                MessageBox.Show(projectExists
                                    ? "Projet mis à jour avec succès!"
                                    : "Projet enregistré avec succès!",
                                    "Succès",
                                    MessageBoxButton.OK, MessageBoxImage.Information);
                                NewProjectCheckBox.IsChecked = false;

                                LoadManagerCompaniesAsync(projectName, clientName);
                                LoadControllerCompaniesAsync(projectName, clientName);
                                ManagerCompanyComboBox.Visibility = Visibility.Visible;
                                NameComboPanel.Visibility = Visibility.Visible;
                                ProjectContactComboPanel.Visibility= Visibility.Visible;
                                ProjectContactComboBox.Visibility = Visibility.Visible;
                                ProjectContactFirstNamePanel.Visibility = Visibility.Collapsed;
                                ProjectContactLastNamePanel.Visibility = Visibility.Collapsed;
                                FirstNamePanel.Visibility = Visibility.Collapsed;
                                LastNamePanel.Visibility = Visibility.Collapsed;
                                NameComboPanel1.Visibility = Visibility.Visible;
                                FirstNamePanel1.Visibility = Visibility.Collapsed;
                                LastNamePanel1.Visibility = Visibility.Collapsed;
                                ManagerCompanyTextBox.Visibility = Visibility.Collapsed;
                                ControllerCompanyComboBox.Visibility = Visibility.Visible;
                                ControllerTextBox.Visibility = Visibility.Collapsed;
                                ManagerCompanyComboBox.SelectedIndex = 0;
                                LoadProjectComboBox(clientName);
                                LoadContactsForSelectedProject(projectName, clientName);
                                ProjectContactComboBox.SelectedIndex = 0;
                            });
                        }
                        catch (Exception ex)
                        {
                            transaction.Rollback();
                            MessageBox.Show($"Error saving project: {ex.Message}", "Error",
                                MessageBoxButton.OK, MessageBoxImage.Error);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                await Application.Current.Dispatcher.InvokeAsync(() =>
                {
                    MessageBox.Show($"Erreur lors de l'enregistrement: {ex.Message}", "Erreur",
                                  MessageBoxButton.OK, MessageBoxImage.Error);
                });
            }
        }


        private async Task<bool> ProjectExistsAsync(SQLiteConnection connection, string projectName, string clientName)
        {
            string query = "SELECT COUNT(*) FROM Projects WHERE ProjectName = @ProjectName AND ClientName = @ClientName";

            using (var command = new SQLiteCommand(query, connection))
            {
                command.Parameters.AddWithValue("@ProjectName", projectName);
                command.Parameters.AddWithValue("@ClientName", clientName);

                long count = (long)await command.ExecuteScalarAsync();
                return count > 0;
            }
        }

        private async Task UpdateProjectAsync(SQLiteConnection connection, string projectName, string clientName)
        {
            string updateQuery = @"
        UPDATE Projects SET
            Address = @Address,
            City = @City,
            PostalCode = @PostalCode,
            ProjectType = @ProjectType,
            Work = @Work,
            Category = @Category,
            StartDate = @StartDate,
            EndDate = @EndDate
        WHERE ProjectName = @ProjectName AND ClientName = @ClientName";

            using (var command = new SQLiteCommand(updateQuery, connection))
            {
                command.Parameters.AddWithValue("@ProjectName", projectName);
                command.Parameters.AddWithValue("@ClientName", clientName);
                command.Parameters.AddWithValue("@Address", ProjectAddressTextBox.Text);
                command.Parameters.AddWithValue("@City", ProjectCityTextBox.Text);
                command.Parameters.AddWithValue("@PostalCode", ProjectPostalCodeTextBox.Text);
                command.Parameters.AddWithValue("@Work", ProjectWorkTextBox.Text);
                command.Parameters.AddWithValue("@ProjectType", ProjectTypeComboBox.SelectedItem?.ToString());
                command.Parameters.AddWithValue("@Category", ProjectCategoryComboBox.SelectedItem?.ToString());
                command.Parameters.AddWithValue("@StartDate", ProjectStartDatePicker.SelectedDate ?? (object)DBNull.Value);
                command.Parameters.AddWithValue("@EndDate", ProjectEndDatePicker.SelectedDate ?? (object)DBNull.Value);

                await command.ExecuteNonQueryAsync();
            }
        }

        private async Task UpdateContactAsync(SQLiteConnection connection, string projectName, string clientName)
        {
            string contactName = $"{ProjectContactLastNameTextBox.Text} {ProjectContactFirstNameTextBox.Text}".Trim();

            string updateQuery = @"
        UPDATE ProjectContacts SET
            Phone = @Phone,
            Email = @Email,
            Position = @Position
        WHERE ProjectName = @ProjectName AND ContactName = @ContactName";

            using (var command = new SQLiteCommand(updateQuery, connection))
            {
                command.Parameters.AddWithValue("@ProjectName", projectName);
                command.Parameters.AddWithValue("@ContactName", contactName);
                command.Parameters.AddWithValue("@Phone", ProjectPhoneTextBox.Text);
                command.Parameters.AddWithValue("@Email", ProjectEmailTextBox.Text);
                command.Parameters.AddWithValue("@Position", ProjectPositionTextBox.Text);

                await command.ExecuteNonQueryAsync();
            }
        }
        private async Task<bool> ContactExistsAsync(SQLiteConnection connection, string projectName, string contactName)
        {
            const string query = "SELECT 1 FROM Contacts WHERE ProjectName = @ProjectName AND ContactName = @ContactName LIMIT 1";
            using (var command = new SQLiteCommand(query, connection))
            {
                command.Parameters.AddWithValue("@ProjectName", projectName);
                command.Parameters.AddWithValue("@ContactName", contactName);
                return (await command.ExecuteScalarAsync()) != null;
            }
        }
        private async Task UpdateProjectCategoriesAsync(SQLiteConnection connection, string projectName, string clientName)
        {
            // First delete existing categories
            string deleteQuery = "DELETE FROM ProjectCategories WHERE ProjectName = @ProjectName AND ClientName = @ClientName";
            using (var deleteCommand = new SQLiteCommand(deleteQuery, connection))
            {
                deleteCommand.Parameters.AddWithValue("@ProjectName", projectName);
                deleteCommand.Parameters.AddWithValue("@ClientName", clientName);
                await deleteCommand.ExecuteNonQueryAsync();
            }

            // Then insert updated categories (same as SaveProjectCategories)
            await SaveProjectCategories(connection, projectName, clientName);
        }
        private async Task SaveProjectCategories(SQLiteConnection connection, string projectName, string clientName)
        {
            try
            {


                string insertQuery = @"
        INSERT INTO ProjectCategories (
            ProjectName, ClientName, ERP, ERT, IGH, Habitation, ICPE, Installation, Extension, Modification
        ) VALUES (
            @ProjectName, @ClientName, @ERP, @ERT, @IGH, @Habitation, @ICPE, @Installation, @Extension, @Modification
        )";

                using (var command = new SQLiteCommand(insertQuery, connection))
                {
                    command.Parameters.AddWithValue("@ProjectName", projectName);
                    command.Parameters.AddWithValue("@ClientName", clientName);
                    command.Parameters.AddWithValue("@ERP", ERPCheckBox.IsChecked ?? false);
                    command.Parameters.AddWithValue("@ERT", ERTCheckBox.IsChecked ?? false);
                    command.Parameters.AddWithValue("@IGH", IGHCheckBox.IsChecked ?? false);
                    command.Parameters.AddWithValue("@Habitation", HabitationCheckBox.IsChecked ?? false);
                    command.Parameters.AddWithValue("@ICPE", ICPECheckBox.IsChecked ?? false);
                    command.Parameters.AddWithValue("@Installation", InstallationCheckBox.IsChecked ?? false);
                    command.Parameters.AddWithValue("@Extension", ExtensionCheckBox.IsChecked ?? false);
                    command.Parameters.AddWithValue("@Modification", ModificationCheckBox.IsChecked ?? false);

                    await command.ExecuteNonQueryAsync();
                }
            }
            catch (Exception ex)
            {
                throw new Exception("Failed to save project categories: " + ex.Message, ex);
            }
        }

        private async Task InsertProjectAsync(SQLiteConnection connection, string projectName, string clientName)
        {
            string insertQuery = @"
        INSERT INTO Projects (
            ProjectName, ClientName, Address, City, PostalCode,
            ProjectType, Category, StartDate, EndDate, Work, Affairs
        ) VALUES (
            @ProjectName, @ClientName, @Address, @City, @PostalCode,
            @ProjectType, @Category, @StartDate, @EndDate, @Work, @Affairs
        )";

            using (var command = new SQLiteCommand(insertQuery, connection))
            {
                command.Parameters.AddWithValue("@ProjectName", projectName);
                command.Parameters.AddWithValue("@ClientName", clientName);
                command.Parameters.AddWithValue("@Address", ProjectAddressTextBox.Text);
                command.Parameters.AddWithValue("@City", ProjectCityTextBox.Text);
                command.Parameters.AddWithValue("@PostalCode", ProjectPostalCodeTextBox.Text);
                command.Parameters.AddWithValue("@Work", ProjectWorkTextBox.Text);
                command.Parameters.AddWithValue("@ProjectType", ProjectTypeComboBox.SelectedItem?.ToString());
                command.Parameters.AddWithValue("@Category", ProjectCategoryComboBox.SelectedItem?.ToString());
                command.Parameters.AddWithValue("@StartDate", ProjectStartDatePicker.SelectedDate ?? (object)DBNull.Value);
                command.Parameters.AddWithValue("@EndDate", ProjectEndDatePicker.SelectedDate ?? (object)DBNull.Value);
                command.Parameters.AddWithValue("@Affairs", DBNull.Value);

                await command.ExecuteNonQueryAsync();
            }
        }
        private async Task InsertProjectContactAsync(SQLiteConnection connection, string projectName, string clientName)
        {
            string contactName = $"{ProjectContactLastNameTextBox.Text} {ProjectContactFirstNameTextBox.Text}".Trim();

            string insertQuery = @"
INSERT INTO ProjectContacts (
    ClientName, ProjectName, ContactName, Phone, Email, Position
) VALUES (
    @ClientName, @ProjectName, @ContactName, @Phone, @Email, @Position
)";

            using (var command = new SQLiteCommand(insertQuery, connection))
            {
                command.Parameters.AddWithValue("@ClientName", clientName);
                command.Parameters.AddWithValue("@ProjectName", projectName);
                command.Parameters.AddWithValue("@ContactName", contactName);
                command.Parameters.AddWithValue("@Phone", ProjectPhoneTextBox.Text);
                command.Parameters.AddWithValue("@Email", ProjectEmailTextBox.Text);
                command.Parameters.AddWithValue("@Position", ProjectPositionTextBox.Text);

                await command.ExecuteNonQueryAsync();
            }
        }
        private bool ValidateProjectInputs()
        {
            string projectName = ProjectComboBox.Visibility == Visibility.Visible
                ? ProjectComboBox.SelectedItem?.ToString()
                : ProjectNameTextBox.Text;

            if (string.IsNullOrWhiteSpace(projectName))
            {
                MessageBox.Show("Veuillez entrer un nom de projet", "Champ requis",
                              MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }

            if (string.IsNullOrWhiteSpace(ClientComboBox.SelectedItem?.ToString()))
            {
                MessageBox.Show("Veuillez sélectionner un client", "Champ requis",
                              MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }

            return true;
        }

        private async void LoadProjectComboBox(string clientName)
        {
            if (string.IsNullOrWhiteSpace(clientName))
            {
                ProjectComboBox.ItemsSource = null;
                return;
            }

            try
            {
                List<string> projects = new List<string>();

                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    string query = "SELECT ProjectName FROM Projects WHERE ClientName = @ClientName ORDER BY ProjectName";

                    using (var command = new SQLiteCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@ClientName", clientName);

                        using (var reader = await command.ExecuteReaderAsync())
                        {
                            while (await reader.ReadAsync())
                            {
                                projects.Add(reader["ProjectName"].ToString());
                            }
                        }
                    }
                }

                await Application.Current.Dispatcher.InvokeAsync(() =>
                {
                    ProjectComboBox.ItemsSource = projects;
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur lors du chargement des projets: {ex.Message}", "Erreur",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private async void LoadClientComboBox()
        {
            try
            {
                List<string> clients = new List<string>();

                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    string query = "SELECT ClientName FROM Clients ORDER BY ClientName";

                    using (var command = new SQLiteCommand(query, connection))
                    {
                        using (var reader = await command.ExecuteReaderAsync())
                        {
                            while (await reader.ReadAsync())
                            {
                                clients.Add(reader["ClientName"].ToString());
                            }
                        }
                    }
                }

                await Application.Current.Dispatcher.InvokeAsync(() =>
                {
                    ClientComboBox.ItemsSource = clients;
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading clients: {ex.Message}", "Error",
                               MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private async void LoadClientDetails(string clientName)
        {
            try
            {
                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    string clientQuery = "SELECT Address, PostalCode, City FROM Clients WHERE ClientName = @clientName";

                    using (var command = new SQLiteCommand(clientQuery, connection))
                    {
                        command.Parameters.AddWithValue("@clientName", clientName);

                        using (var reader = await command.ExecuteReaderAsync())
                        {
                            if (await reader.ReadAsync())
                            {
                                await Application.Current.Dispatcher.InvokeAsync(() =>
                                {
                                    AddressTextBox.Text = reader["Address"]?.ToString() ?? string.Empty;
                                    PostalCodeTextBox.Text = reader["PostalCode"]?.ToString() ?? string.Empty;
                                    CityTextBox.Text = reader["City"]?.ToString() ?? string.Empty;

                                    // Since Position is now in Contacts, we clear it here
                                    PositionTextBox.Text = string.Empty;
                                });
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading client details: {ex.Message}", "Error",
                                MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private async void ContactComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (ContactComboBox.SelectedItem == null || ClientComboBox.SelectedItem == null)
                return;

            string selectedContactName = ContactComboBox.SelectedItem.ToString();
            string selectedClientName = ClientComboBox.SelectedItem.ToString();

            try
            {
                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    string contactQuery = @"
                SELECT ContactName, Phone, Email, Position
                FROM Contacts
                WHERE ClientName = @clientName AND ContactName = @contactName";

                    using (var command = new SQLiteCommand(contactQuery, connection))
                    {
                        command.Parameters.AddWithValue("@clientName", selectedClientName);
                        command.Parameters.AddWithValue("@contactName", selectedContactName);

                        using (var reader = await command.ExecuteReaderAsync())
                        {
                            if (await reader.ReadAsync())
                            {
                                await Application.Current.Dispatcher.InvokeAsync(() =>
                                {
                                    //ContactNameTextBox.Text = reader["ContactName"]?.ToString() ?? string.Empty;
                                    PhoneTextBox.Text = reader["Phone"]?.ToString() ?? string.Empty;
                                    EmailTextBox.Text = reader["Email"]?.ToString() ?? string.Empty;
                                    PositionTextBox.Text = reader["Position"]?.ToString() ?? string.Empty;
                                });
                            }
                            else
                            {
                                await Application.Current.Dispatcher.InvokeAsync(() =>
                                {
                                    //ContactNameTextBox.Text = string.Empty;
                                    PhoneTextBox.Text = string.Empty;
                                    EmailTextBox.Text = string.Empty;
                                    PositionTextBox.Text = string.Empty;
                                });
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading contact details: {ex.Message}", "Error",
                                MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }




        private void ClearClientFields()
        {
            AddressTextBox.Text = string.Empty;
            PostalCodeTextBox.Text = string.Empty;
            CityTextBox.Text = string.Empty;
            PhoneTextBox.Text = string.Empty;
            EmailTextBox.Text = string.Empty;
            PositionTextBox.Text = string.Empty;
            ContactFirstNameTextBox.Text = string.Empty;
            ContactLastNameTextBox.Text = string.Empty;
            ClientNameTextBox.Text = string.Empty;
            ClientComboBox.SelectedIndex = -1;
            ContactComboBox.Visibility = Visibility.Visible;
            ContactComboPanel.Visibility = Visibility.Visible;
            ContactFirstNamePanel.Visibility = Visibility.Collapsed;
            ContactLastNamePanel.Visibility = Visibility.Collapsed;
            ContactComboBox.SelectedIndex = -1;
        }

        private void ClearProjectForm()
        {
            ProjectComboBox.SelectedIndex = -1;
            ProjectNameTextBox.Clear();
            ProjectAddressTextBox.Clear();
            ProjectPostalCodeTextBox.Clear();
            ProjectCityTextBox.Clear();
            ProjectWorkTextBox.Clear();
            ProjectTypeComboBox.SelectedIndex = -1;
            ProjectCategoryComboBox.SelectedIndex = -1;
            ProjectContactFirstNameTextBox.Clear();
            ProjectContactLastNameTextBox.Clear();
            ProjectPhoneTextBox.Clear();
            ProjectEmailTextBox.Clear();
            ProjectPositionTextBox.Clear();
            ProjectStartDatePicker.SelectedDate = null;
            ProjectEndDatePicker.SelectedDate = null;
            ERPCheckBox.IsChecked = false;
            ERTCheckBox.IsChecked = false;
            IGHCheckBox.IsChecked = false;
            HabitationCheckBox.IsChecked = false;
            ICPECheckBox.IsChecked = false;
            FileNumberTextBox.Text = string.Empty;
        }

        private void NewProjectCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            ProjectNameTextBox.Visibility = Visibility.Visible;
            ProjectComboBox.Visibility = Visibility.Collapsed;
            ProjectContactFirstNameTextBox.Visibility = Visibility.Visible;
            ProjectContactLastNameTextBox.Visibility = Visibility.Visible;
            ProjectContactLastNamePanel.Visibility = Visibility.Visible;
            ProjectContactFirstNamePanel.Visibility = Visibility.Visible;
            ProjectContactComboBox.Visibility = Visibility.Collapsed;
            ProjectContactComboPanel.Visibility = Visibility.Collapsed;


            ManagerCompanyComboBox.Visibility = Visibility.Collapsed;
            ManagerCompanyTextBox.Visibility = Visibility.Visible;
            ControllerCompanyComboBox.Visibility = Visibility.Collapsed;
            ControllerTextBox.Visibility = Visibility.Visible;
            ManagerContactBtn.IsEnabled = false;
            ControllerContactBtn.IsEnabled= false;
            LastNamePanel.Visibility = Visibility.Visible;
            FirstNamePanel.Visibility = Visibility.Visible;
            NameComboPanel.Visibility = Visibility.Collapsed;
            LastNamePanel1.Visibility = Visibility.Visible;
            FirstNamePanel1.Visibility = Visibility.Visible;
            NameComboPanel1.Visibility = Visibility.Collapsed;


            ClearMissionInputs();
            EnableAllControls();
            ClearProjectFields();
            
        }

        private void NewProjectCheckBox_Unchecked(object sender, RoutedEventArgs e)
        {
            ProjectComboBox.Visibility = Visibility.Visible;
            ProjectComboBox.SelectedIndex = -1;
            ProjectNameTextBox.Visibility = Visibility.Collapsed;
            ManagerCompanyComboBox.Visibility = Visibility.Visible;
            ManagerCompanyTextBox.Visibility= Visibility.Collapsed;
            ControllerTextBox.Visibility = Visibility.Collapsed;
            ControllerCompanyComboBox.Visibility = Visibility.Visible;
            LastNamePanel.Visibility = Visibility.Collapsed;
            FirstNamePanel.Visibility = Visibility.Collapsed;
            NameComboPanel.Visibility = Visibility.Visible;
            LastNamePanel1.Visibility = Visibility.Collapsed;
            FirstNamePanel1.Visibility = Visibility.Collapsed;
            NameComboPanel1.Visibility = Visibility.Visible;
            ControllerNameComboBox.SelectedIndex = -1;
            ProjectAddressTextBox.IsEnabled = false;
            ProjectPostalCodeTextBox.IsEnabled = false;
            ProjectCityTextBox.IsEnabled = false;
            ProjectTypeComboBox.IsEnabled = false;
            ProjectCategoryComboBox.IsEnabled = false;
            ProjectStartDatePicker.IsEnabled = false;
            ProjectEndDatePicker.IsEnabled = false;
            ProjectContactFirstNameTextBox.IsEnabled = false;
            ProjectContactLastNameTextBox.IsEnabled = false;
            ProjectPhoneTextBox.IsEnabled = false;
            ProjectEmailTextBox.IsEnabled = false;
            ProjectPositionTextBox.IsEnabled = false;
            ProjectWorkTextBox.IsEnabled = false;
            ClearMissionInputs();
            if (ClientComboBox.SelectedItem != null)
            {
                LoadProjectComboBox(ClientComboBox.SelectedItem.ToString());
            }
        }

        private void NewClientCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            // First ensure the checkbox is actually checked
            if (NewClientCheckBox.IsChecked != true) return;

            // Client controls
            ClientComboBox.Visibility = Visibility.Collapsed;
            ClientNameTextBox.Visibility = Visibility.Visible;
            ClientNameTextBox.IsEnabled = true;

            // Address controls
            AddressTextBox.IsEnabled = true;
            PostalCodeTextBox.IsEnabled = true;
            CityTextBox.IsEnabled = true;

            // Contact controls - use BeginInvoke to ensure proper timing
            Dispatcher.BeginInvoke(new Action(() =>
            {
                // Contact selection controls
                ContactComboBox.Visibility = Visibility.Collapsed;

                ContactComboPanel.Visibility = Visibility.Collapsed;
                ContactComboBox.IsEnabled = false;
                ContactFirstNamePanel.Visibility = Visibility.Visible;
                ContactLastNamePanel.Visibility = Visibility.Visible;
                ContactLastNameTextBox.IsEnabled = true;
                ContactFirstNameTextBox.IsEnabled = true;

                // Contact information fields
                PhoneTextBox.IsEnabled = true;
                EmailTextBox.IsEnabled = true;
                PositionTextBox.IsEnabled = true;

                // Force a layout update
                ContactComboBox.UpdateLayout();
                ContactFirstNameTextBox.UpdateLayout();
                ContactLastNameTextBox.UpdateLayout();
            }), DispatcherPriority.Render);

            // Clear fields
            ClearClientFields();
        }
        private void NewClientCheckBox_Unchecked(object sender, RoutedEventArgs e)
        {
            // Client name controls
            ClientComboBox.Visibility = Visibility.Visible;
            ClientNameTextBox.Visibility = Visibility.Collapsed;

            // Address controls
            AddressTextBox.IsEnabled = false;
            PostalCodeTextBox.IsEnabled = false;
            CityTextBox.IsEnabled = false;

            // Contact controls
            ContactComboBox.Visibility = Visibility.Visible;
            ContactComboPanel.Visibility = Visibility.Visible;
            ContactComboBox.IsEnabled = true;
            ContactFirstNamePanel.Visibility = Visibility.Collapsed;
            ContactLastNamePanel.Visibility = Visibility.Collapsed;
            ContactFirstNameTextBox.IsEnabled = false;
            ContactLastNameTextBox.IsEnabled = false;

            // Other contact info
            PhoneTextBox.IsEnabled = false;
            EmailTextBox.IsEnabled = false;
            PositionTextBox.IsEnabled = false;

            // Force immediate UI update
            Dispatcher.Invoke(() => { }, DispatcherPriority.Render);
        }
        private void ClientComboBox_Loaded(object sender, RoutedEventArgs e)
        {
            LoadClientComboBox();
        }

        private void ClientComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (ClientComboBox.SelectedItem == null || NewClientCheckBox.IsChecked == true)
            {
                ProjectComboBox.IsEnabled = false;
                NewProjectCheckBox.IsEnabled = false;
                return;
            }
           
            ClearProjectAllFields();
            ClearMissionInputs();
            ProjectComboBox.IsEnabled = true;
            NewProjectCheckBox.IsEnabled = true;
            EnableClientFields();
            string selectedClientName = ClientComboBox.SelectedItem.ToString();
            LoadClientDetails(selectedClientName);
            LoadContactsForSelectedClient();
            LoadProjectComboBox(selectedClientName);
            

        }
        private async void ProjectContactComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (ProjectContactComboBox.SelectedItem == null ||
                ProjectComboBox.SelectedItem == null ||
                ClientComboBox.SelectedItem == null) return;

            try
            {
                string contactName = ProjectContactComboBox.SelectedItem.ToString();
                string projectName = ProjectComboBox.SelectedItem.ToString();
                string clientName = ClientComboBox.SelectedItem.ToString();

                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    string contactQuery = @"SELECT * FROM ProjectContacts 
                                 WHERE ClientName = @ClientName 
                                 AND ProjectName = @ProjectName 
                                 AND ContactName = @ContactName";

                    using (var command = new SQLiteCommand(contactQuery, connection))
                    {
                        command.Parameters.AddWithValue("@ClientName", clientName);
                        command.Parameters.AddWithValue("@ProjectName", projectName);
                        command.Parameters.AddWithValue("@ContactName", contactName);

                        using (var reader = await command.ExecuteReaderAsync())
                        {
                            if (await reader.ReadAsync())
                            {
                                await Application.Current.Dispatcher.InvokeAsync(() =>
                                {
                                    ProjectPhoneTextBox.Text = reader["Phone"]?.ToString() ?? string.Empty;
                                    ProjectEmailTextBox.Text = reader["Email"]?.ToString() ?? string.Empty;
                                    ProjectPositionTextBox.Text = reader["Position"]?.ToString() ?? string.Empty;
                                });
                            }
                            else
                            {
                                await Application.Current.Dispatcher.InvokeAsync(() =>
                                {
                                    ProjectPhoneTextBox.Text = string.Empty;
                                    ProjectEmailTextBox.Text = string.Empty;
                                    ProjectPositionTextBox.Text = string.Empty;
                                });
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading contact details: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void ProjectComboBox_Loaded(object sender, RoutedEventArgs e)
        {
            if (ClientComboBox.SelectedItem != null)
            {
                LoadProjectComboBox(ClientComboBox.SelectedItem.ToString());
            }
        }
        private async Task LoadProjectCategories(string projectName, string clientName)
        {
            try
            {
                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    string query = "SELECT * FROM ProjectCategories WHERE ProjectName = @ProjectName AND ClientName = @ClientName";

                    using (var command = new SQLiteCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@ProjectName", projectName);
                        command.Parameters.AddWithValue("@ClientName", clientName);

                        using (var reader = await command.ExecuteReaderAsync())
                        {
                            if (await reader.ReadAsync())
                            {
                                await Application.Current.Dispatcher.InvokeAsync(() =>
                                {
                                    ERPCheckBox.IsChecked = Convert.ToBoolean(reader["ERP"]);
                                    ERTCheckBox.IsChecked = Convert.ToBoolean(reader["ERT"]);
                                    IGHCheckBox.IsChecked = Convert.ToBoolean(reader["IGH"]);
                                    HabitationCheckBox.IsChecked = Convert.ToBoolean(reader["Habitation"]);
                                    ICPECheckBox.IsChecked = Convert.ToBoolean(reader["ICPE"]);
                                    InstallationCheckBox.IsChecked = Convert.ToBoolean(reader["Installation"]);
                                    ModificationCheckBox.IsChecked = Convert.ToBoolean(reader["Modification"]);
                                    ExtensionCheckBox.IsChecked = Convert.ToBoolean(reader["Extension"]);
                                });
                            }
                            else
                            {
                                await Application.Current.Dispatcher.InvokeAsync(() =>
                                {
                                    // Clear checkboxes if no record found
                                    ERPCheckBox.IsChecked = false;
                                    ERTCheckBox.IsChecked = false;
                                    IGHCheckBox.IsChecked = false;
                                    HabitationCheckBox.IsChecked = false;
                                    ICPECheckBox.IsChecked = false;
                                    InstallationCheckBox.IsChecked = false;
                                    ExtensionCheckBox.IsChecked = false;
                                    ModificationCheckBox.IsChecked = false;
                                });
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading project categories: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private async void ProjectComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (ProjectComboBox.SelectedItem == null || ClientComboBox.SelectedItem == null) return;

            try
            {
                ManagerCompanyComboBox.Visibility = Visibility.Visible;
                ManagerCompanyTextBox.Visibility = Visibility.Collapsed;
                ControllerCompanyComboBox.Visibility = Visibility.Visible;
                ControllerTextBox.Visibility = Visibility.Collapsed;
                ManagerCompanyComboBox.IsEnabled = true;
                ControllerCompanyComboBox.IsEnabled = true;
                ManagerContactBtn.IsEnabled = true;
                ControllerContactBtn.IsEnabled = true;
                string projectName = ProjectComboBox.SelectedItem.ToString();
                string clientName = ClientComboBox.SelectedItem.ToString();
                // Call SetProjectName on the main window
                var mainWindow = Application.Current.Windows.OfType<MainWindow>().FirstOrDefault();
                if (mainWindow != null)
                {
                    mainWindow.SetProjectName(projectName);

                }
                DeleteProjectFiles();
                await LoadProjectCategories(projectName, clientName);
                EnableAllControls();
                

                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    // Load project details
                    string projectQuery = @"SELECT * FROM Projects 
                                  WHERE ClientName = @ClientName AND ProjectName = @ProjectName";

                    // Load file number
                    string fileNumber = await LoadFileNumberAsync(connection, clientName, projectName);

                    await Application.Current.Dispatcher.InvokeAsync(() =>
                    {
                        FileNumberTextBox.Text = fileNumber;
                    });

                    // Load project information
                    using (var projectCommand = new SQLiteCommand(projectQuery, connection))
                    {
                        projectCommand.Parameters.AddWithValue("@ClientName", clientName);
                        projectCommand.Parameters.AddWithValue("@ProjectName", projectName);

                        using (var reader = await projectCommand.ExecuteReaderAsync())
                        {
                            if (await reader.ReadAsync())
                            {
                                await Application.Current.Dispatcher.InvokeAsync(() =>
                                {
                                    // Project fields
                                    ProjectAddressTextBox.Text = reader["Address"]?.ToString() ?? string.Empty;
                                    ProjectCityTextBox.Text = reader["City"]?.ToString() ?? string.Empty;
                                    ProjectPostalCodeTextBox.Text = reader["PostalCode"]?.ToString() ?? string.Empty;
                                    ProjectWorkTextBox.Text = reader["Work"]?.ToString() ?? string.Empty;
                                    ProjectTypeComboBox.SelectedItem = reader["ProjectType"]?.ToString();
                                    ProjectCategoryComboBox.SelectedItem = reader["Category"]?.ToString();

                                    if (reader["StartDate"] != DBNull.Value)
                                    {
                                        ProjectStartDatePicker.SelectedDate = Convert.ToDateTime(reader["StartDate"]);
                                    }
                                    if (reader["EndDate"] != DBNull.Value)
                                    {
                                        ProjectEndDatePicker.SelectedDate = Convert.ToDateTime(reader["EndDate"]);
                                    }
                                });
                            }
                        }
                    }
                }
                
                if (mainWindow != null)
                {
                    // Access the cached PVRT instance and reset FTS entries
                    mainWindow.ResetPVRTFTSEntries();
                }

                // Load contacts for the selected project
                await LoadContactsForSelectedProject(projectName, clientName);
                await LoadManagerCompaniesAsync(projectName, clientName);
                await LoadControllerCompaniesAsync(projectName, clientName);
                ProjectContactFirstNameTextBox.Visibility = Visibility.Collapsed;
                ProjectContactLastNameTextBox.Visibility = Visibility.Collapsed;
                ProjectContactLastNamePanel.Visibility = Visibility.Collapsed;
                ProjectContactFirstNamePanel.Visibility = Visibility.Collapsed;

                ProjectContactComboBox.Visibility = Visibility.Visible;
                ProjectContactComboPanel.Visibility = Visibility.Visible;
                CreateProjectDetailsFile(projectName);
                await Application.Current.Dispatcher.InvokeAsync(() =>
                {
                    LoadMissions(projectName, clientName);
                    LoadLabelMissionAsync();
                });

                if (mainWindow != null && mainWindow.cachedDossi != null)
                {
                    mainWindow.cachedDossi.RefreshDossierPath();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading project details: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void DeleteProjectFiles()
        {
            try
            {
                // Get the current project directory
                string projectDirectory = Directory.GetCurrentDirectory();

                // Define the file names to delete
                string[] filesToDelete = { "Project_Owner.txt", "CCF_details.txt" };

                bool anyFileDeleted = false;

                foreach (string fileName in filesToDelete)
                {
                    string filePath = Path.Combine(projectDirectory, fileName);

                    if (File.Exists(filePath))
                    {
                        File.Delete(filePath);
                        Console.WriteLine($"Successfully deleted: {filePath}");
                        anyFileDeleted = true;
                    }
                    else
                    {
                        Console.WriteLine($"File not found: {filePath}");
                    }
                }

              
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error deleting project files: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private async void ManagerCompanyComboBox_Loaded(object sender, RoutedEventArgs e)
        {
            try
            {
                var comboBox = (ComboBox)sender;
                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    // Create list to store companies
                    var companies = new List<string>();

                    // Get distinct company names using SQLiteCommand
                    using (var command = new SQLiteCommand(
                        "SELECT DISTINCT Company FROM Manager WHERE Company IS NOT NULL AND Company != ''",
                        connection))
                    {
                        using (var reader = await command.ExecuteReaderAsync())
                        {
                            while (await reader.ReadAsync())
                            {
                                companies.Add(reader["Company"].ToString());
                            }
                        }
                    }

                    await Application.Current.Dispatcher.InvokeAsync(() =>
                    {
                        comboBox.ItemsSource = companies;
                        comboBox.SelectedIndex = -1;
                    });
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading company list: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }


        private async void ManagerCompanyComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (ManagerCompanyComboBox.SelectedItem == null)
                return;

            string selectedCompany = ManagerCompanyComboBox.SelectedItem.ToString();

            try
            {
                // Clear fields first to avoid showing old data
                await Application.Current.Dispatcher.InvokeAsync(() =>
                {
                    ManagerLastNameTextBox.Text = string.Empty;
                    ManagerFirstNameTextBox.Text = string.Empty;
                    ManagerPhoneTextBox.Text = string.Empty;
                    ManagerEmailTextBox.Text = string.Empty;
                    ManagerAddressTextBox.Text = string.Empty;
                    ManagerNameComboBox.Items.Clear();
                    ManagerNameComboBox.SelectedIndex = -1;
                });

                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    // ✅ First load all managers for ComboBox items
                    using (var commandAll = new SQLiteCommand(
                        @"SELECT FirstName, LastName 
                  FROM Manager 
                  WHERE Company = @Company", connection))
                    {
                        commandAll.Parameters.AddWithValue("@Company", selectedCompany);

                        using (var readerAll = await commandAll.ExecuteReaderAsync())
                        {
                            await Application.Current.Dispatcher.InvokeAsync(async () =>
                            {
                                ManagerNameComboBox.Items.Clear();
                                while (await readerAll.ReadAsync())
                                {
                                    string firstName = readerAll["FirstName"]?.ToString() ?? "";
                                    string lastName = readerAll["LastName"]?.ToString() ?? "";
                                    string fullName = $"{firstName} {lastName}".Trim();
                                    ManagerNameComboBox.Items.Add(fullName);
                                }
                            });
                        }
                    }

                    // ✅ Now get the most recent manager for details & selection
                    using (var command = new SQLiteCommand(
                        @"SELECT LastName, FirstName, Phone, Email, Address 
                  FROM Manager 
                  WHERE Company = @Company
                  ORDER BY CreatedDate DESC
                  LIMIT 1", connection))
                    {
                        command.Parameters.AddWithValue("@Company", selectedCompany);

                        using (var reader = await command.ExecuteReaderAsync())
                        {
                            if (await reader.ReadAsync())
                            {
                                string firstName = reader["FirstName"]?.ToString() ?? "";
                                string lastName = reader["LastName"]?.ToString() ?? "";
                                string fullName = $"{firstName} {lastName}".Trim();

                                await Application.Current.Dispatcher.InvokeAsync(() =>
                                {
                                    ManagerLastNameTextBox.Text = lastName;
                                    ManagerFirstNameTextBox.Text = firstName;
                                    ManagerPhoneTextBox.Text = reader["Phone"]?.ToString() ?? "";
                                    ManagerEmailTextBox.Text = reader["Email"]?.ToString() ?? "";
                                    ManagerAddressTextBox.Text = reader["Address"]?.ToString() ?? "";

                                    // ✅ Set selected item in ComboBox if it exists
                                    if (ManagerNameComboBox.Items.Contains(fullName))
                                    {
                                        ManagerNameComboBox.SelectedItem = fullName;
                                    }
                                });
                            }
                        }
                    }

                    // ✅ Update project details file
                    if (ProjectComboBox.SelectedItem != null)
                    {
                        CreateProjectDetailsFile(ProjectComboBox.SelectedItem.ToString());
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading manager data: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private async void ControllerCompanyComboBox_Loaded(object sender, RoutedEventArgs e)
        {
            try
            {
                var comboBox = (ComboBox)sender;
                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();
                    var companies = new List<string>();

                    using (var command = new SQLiteCommand(
                        "SELECT DISTINCT Company FROM Controller WHERE Company IS NOT NULL AND Company != ''",
                        connection))
                    {
                        using (var reader = await command.ExecuteReaderAsync())
                        {
                            while (await reader.ReadAsync())
                            {
                                companies.Add(reader["Company"].ToString());
                            }
                        }
                    }

                    await Application.Current.Dispatcher.InvokeAsync(() =>
                    {
                        comboBox.ItemsSource = companies;
                        comboBox.SelectedIndex = -1;
                    });
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading controller company list: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private async void ControllerCompanyComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (ControllerCompanyComboBox.SelectedItem == null)
                return;

            string selectedCompany = ControllerCompanyComboBox.SelectedItem.ToString();

            try
            {
                // Clear fields first to avoid showing old data
                await Application.Current.Dispatcher.InvokeAsync(() =>
                {
                    ControllerLastNameTextBox.Text = string.Empty;
                    ControllerFirstNameTextBox.Text = string.Empty;
                    ControllerPhoneTextBox.Text = string.Empty;
                    ControllerEmailTextBox.Text = string.Empty;
                    ControllerAddressTextBox.Text = string.Empty;
                    ControllerNameComboBox.Items.Clear();
                    ControllerNameComboBox.SelectedIndex = -1;
                });

                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    // ✅ First load all controllers for ComboBox items
                    using (var commandAll = new SQLiteCommand(
                        @"SELECT FirstName, LastName 
                  FROM Controller 
                  WHERE Company = @Company", connection))
                    {
                        commandAll.Parameters.AddWithValue("@Company", selectedCompany);

                        using (var readerAll = await commandAll.ExecuteReaderAsync())
                        {
                            await Application.Current.Dispatcher.InvokeAsync(async () =>
                            {
                                ControllerNameComboBox.Items.Clear();
                                while (await readerAll.ReadAsync())
                                {
                                    string firstName = readerAll["FirstName"]?.ToString() ?? "";
                                    string lastName = readerAll["LastName"]?.ToString() ?? "";
                                    string fullName = $"{firstName} {lastName}".Trim();
                                    ControllerNameComboBox.Items.Add(fullName);
                                }
                            });
                        }
                    }

                    // ✅ Now get the most recent controller for details & selection
                    using (var command = new SQLiteCommand(
                        @"SELECT LastName, FirstName, Phone, Email, Address 
                  FROM Controller 
                  WHERE Company = @Company
                  ORDER BY CreatedDate DESC
                  LIMIT 1", connection))
                    {
                        command.Parameters.AddWithValue("@Company", selectedCompany);

                        using (var reader = await command.ExecuteReaderAsync())
                        {
                            if (await reader.ReadAsync())
                            {
                                string firstName = reader["FirstName"]?.ToString() ?? "";
                                string lastName = reader["LastName"]?.ToString() ?? "";
                                string fullName = $"{firstName} {lastName}".Trim();

                                await Application.Current.Dispatcher.InvokeAsync(() =>
                                {
                                    ControllerLastNameTextBox.Text = lastName;
                                    ControllerFirstNameTextBox.Text = firstName;
                                    ControllerPhoneTextBox.Text = reader["Phone"]?.ToString() ?? "";
                                    ControllerEmailTextBox.Text = reader["Email"]?.ToString() ?? "";
                                    ControllerAddressTextBox.Text = reader["Address"]?.ToString() ?? "";

                                    // ✅ Set selected item in ComboBox if it exists
                                    if (ControllerNameComboBox.Items.Contains(fullName))
                                    {
                                        ControllerNameComboBox.SelectedItem = fullName;
                                    }
                                });
                            }
                        }
                    }

                    // ✅ Update project details file
                    if (ProjectComboBox.SelectedItem != null)
                    {
                        CreateProjectDetailsFile(ProjectComboBox.SelectedItem.ToString());
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading controller data: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void AddControllerContactButton_Click(object sender, RoutedEventArgs e)
        {
            // Toggle visibility between ComboBox and TextBox
            ControllerCompanyComboBox.Visibility = Visibility.Collapsed;
            ControllerTextBox.Visibility = Visibility.Visible;

            // Enable and clear all controller fields
            ControllerTextBox.IsEnabled = true;
            ControllerTextBox.Text = "";

            ControllerLastNameTextBox.IsEnabled = true;
            ControllerLastNameTextBox.Text = "";


            ControllerFirstNameTextBox.IsEnabled = true;
            ControllerFirstNameTextBox.Text = "";


            ControllerPhoneTextBox.IsEnabled = true;
            ControllerPhoneTextBox.Text = "";


            ControllerEmailTextBox.IsEnabled = true;
            ControllerEmailTextBox.Text = "";
            FirstNamePanel.Visibility = Visibility.Visible;
            LastNamePanel.Visibility = Visibility.Visible;
            NameComboPanel.Visibility = Visibility.Collapsed;

            ControllerAddressTextBox.IsEnabled = true;
            ControllerAddressTextBox.Text = "";


            // Disable the button after click
            ControllerContactBtn.IsEnabled = false;
        }

        private void AddManagerContactButton_Click(object sender, RoutedEventArgs e)
        {
            // Toggle visibility between ComboBox and TextBox
            ManagerCompanyComboBox.Visibility = Visibility.Collapsed;
            ManagerCompanyTextBox.Visibility = Visibility.Visible;

            // Enable and clear all manager fields
            ManagerCompanyTextBox.IsEnabled = true;
            ManagerCompanyTextBox.Text = "";


            ManagerLastNameTextBox.IsEnabled = true;
            ManagerLastNameTextBox.Text = "";


            ManagerFirstNameTextBox.IsEnabled = true;
            ManagerFirstNameTextBox.Text = "";


            ManagerPhoneTextBox.IsEnabled = true;
            ManagerPhoneTextBox.Text = "";

            ManagerEmailTextBox.IsEnabled = true;
            ManagerEmailTextBox.Text = "";


            ManagerAddressTextBox.IsEnabled = true;
            ManagerAddressTextBox.Text = "";
            FirstNamePanel1.Visibility = Visibility.Visible;
            LastNamePanel1.Visibility = Visibility.Visible;
            NameComboPanel1.Visibility = Visibility.Collapsed;

            //// Disable the button after click
            ManagerContactBtn.IsEnabled = false;
        }
        private async Task LoadManagerCompaniesAsync(string clientName, string projectName)
        {
            try
            {
                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    // Query to get all companies ordered by CreatedDate (newest first)
                    string companiesQuery = @"SELECT DISTINCT Company 
                                   FROM Manager
                                   WHERE Company IS NOT NULL AND Company != ''
                                   ORDER BY CreatedDate DESC";

                    await Application.Current.Dispatcher.InvokeAsync(() =>
                    {
                        ManagerCompanyComboBox.Items.Clear(); // Clear existing items
                    });

                    using (var companiesCommand = new SQLiteCommand(companiesQuery, connection))
                    {
                        using (var reader = await companiesCommand.ExecuteReaderAsync())
                        {
                            var companies = new List<string>();
                            while (await reader.ReadAsync())
                            {
                                companies.Add(reader["Company"]?.ToString() ?? string.Empty);
                            }

                            await Application.Current.Dispatcher.InvokeAsync(() =>
                            {
                                foreach (var company in companies)
                                {
                                    ManagerCompanyComboBox.Items.Add(company);
                                }

                                // Select the first item since we ordered by DESC
                                if (ManagerCompanyComboBox.Items.Count > 0)
                                {
                                    ManagerCompanyComboBox.SelectedIndex = 0;
                                }
                                else
                                {
                                    // Clear fields if no companies exist
                                    ManagerCompanyTextBox.Text = string.Empty;
                                    ManagerLastNameTextBox.Text = string.Empty;
                                    ManagerFirstNameTextBox.Text = string.Empty;
                                    ManagerPhoneTextBox.Text = string.Empty;
                                    ManagerEmailTextBox.Text = string.Empty;
                                    ManagerAddressTextBox.Text = string.Empty;
                                }
                            });
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading company list: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private async Task LoadControllerCompaniesAsync(string clientName, string projectName)
        {
            try
            {
                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    // Query to get all controller companies ordered by CreatedDate (newest first)
                    string companiesQuery = @"SELECT DISTINCT Company 
                                   FROM Controller
                                   WHERE Company IS NOT NULL AND Company != ''
                                   ORDER BY CreatedDate DESC";

                    await Application.Current.Dispatcher.InvokeAsync(() =>
                    {
                        ControllerCompanyComboBox.Items.Clear(); // Clear existing items
                    });

                    using (var companiesCommand = new SQLiteCommand(companiesQuery, connection))
                    {
                        using (var reader = await companiesCommand.ExecuteReaderAsync())
                        {
                            var companies = new List<string>();
                            while (await reader.ReadAsync())
                            {
                                companies.Add(reader["Company"]?.ToString() ?? string.Empty);
                            }

                            await Application.Current.Dispatcher.InvokeAsync(() =>
                            {
                                foreach (var company in companies)
                                {
                                    ControllerCompanyComboBox.Items.Add(company);
                                }

                                // Select the first item since we ordered by DESC
                                if (ControllerCompanyComboBox.Items.Count > 0)
                                {
                                    ControllerCompanyComboBox.SelectedIndex = 0;
                                }
                                else
                                {
                                    // Clear fields if no companies exist
                                    ControllerTextBox.Text = string.Empty;
                                    ControllerLastNameTextBox.Text = string.Empty;
                                    ControllerFirstNameTextBox.Text = string.Empty;
                                    ControllerPhoneTextBox.Text = string.Empty;
                                    ControllerEmailTextBox.Text = string.Empty;
                                    ControllerAddressTextBox.Text = string.Empty;
                                }
                            });
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading controller company list: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private async Task LoadContactsForSelectedProject(string projectName, string clientName)
        {
            try
            {
                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    // Query to get all contacts ordered by CreatedDate (newest first)
                    string contactsQuery = @"SELECT ContactName 
                                  FROM ProjectContacts 
                                  WHERE ClientName = @ClientName AND ProjectName = @ProjectName
                                  ORDER BY CreatedDate DESC";

                    await Application.Current.Dispatcher.InvokeAsync(() =>
                    {
                        ProjectContactComboBox.Items.Clear(); // Clear existing items
                    });

                    using (var contactsCommand = new SQLiteCommand(contactsQuery, connection))
                    {
                        contactsCommand.Parameters.AddWithValue("@ClientName", clientName);
                        contactsCommand.Parameters.AddWithValue("@ProjectName", projectName);

                        using (var reader = await contactsCommand.ExecuteReaderAsync())
                        {
                            var contactNames = new List<string>();
                            while (await reader.ReadAsync())
                            {
                                contactNames.Add(reader["ContactName"]?.ToString() ?? string.Empty);
                            }

                            await Application.Current.Dispatcher.InvokeAsync(() =>
                            {
                                foreach (var name in contactNames)
                                {
                                    ProjectContactComboBox.Items.Add(name);
                                }

                                // Select the latest contact (first item since we ordered by DESC)
                                if (ProjectContactComboBox.Items.Count > 0)
                                {
                                    ProjectContactComboBox.SelectedIndex = 0;
                                }
                                else
                                {
                                    // Clear contact fields if no contacts exist
                                    ProjectPhoneTextBox.Text = string.Empty;
                                    ProjectEmailTextBox.Text = string.Empty;
                                    ProjectPositionTextBox.Text = string.Empty;
                                }
                            });
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading contacts: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void AddProjectContactButton_Click(object sender, RoutedEventArgs e)
        {
            // Toggle visibility
            ProjectContactComboBox.Visibility = Visibility.Collapsed;
            ProjectContactComboPanel.Visibility = Visibility.Collapsed;
            ProjectContactFirstNameTextBox.Visibility = Visibility.Visible;
            ProjectContactLastNameTextBox.Visibility = Visibility.Visible;
            ProjectContactLastNamePanel.Visibility = Visibility.Visible;
            ProjectContactFirstNamePanel.Visibility = Visibility.Visible;

            // Clear contact fields
            ProjectContactFirstNameTextBox.Text = string.Empty;
            ProjectContactLastNameTextBox.Text = string.Empty;
            ProjectPhoneTextBox.Text = string.Empty;
            ProjectEmailTextBox.Text = string.Empty;
            ProjectPositionTextBox.Text = string.Empty;

            // Enable editing of contact fields
            ProjectContactFirstNameTextBox.IsEnabled = true;
            ProjectContactLastNameTextBox.IsEnabled = true;
            ProjectPhoneTextBox.IsEnabled = true;
            ProjectEmailTextBox.IsEnabled = true;
            ProjectPositionTextBox.IsEnabled = true;

            // Set focus to the new contact name field
            ProjectContactLastNameTextBox.Focus();
        }
        private void EnableClientFields()
        {
            bool isNewClient = true;
            AddressTextBox.IsEnabled = isNewClient;
            PostalCodeTextBox.IsEnabled = isNewClient;
            CityTextBox.IsEnabled = isNewClient;
            PhoneTextBox.IsEnabled = isNewClient;
            EmailTextBox.IsEnabled = isNewClient;
            PositionTextBox.IsEnabled = isNewClient;
            ContactFirstNameTextBox.IsEnabled = isNewClient;
            ContactLastNameTextBox.IsEnabled = isNewClient;

        }
        private void EnableAllControls()
        {
            // Address section
            ProjectAddressTextBox.IsEnabled = true;
            ProjectPostalCodeTextBox.IsEnabled = true;
            ProjectCityTextBox.IsEnabled = true;
            FileNumberTextBox.IsEnabled = true;
            // Project Type Checkboxes
            ERPCheckBox.IsEnabled = true;
            ERTCheckBox.IsEnabled = true;
            IGHCheckBox.IsEnabled = true;
            HabitationCheckBox.IsEnabled = true;
            ICPECheckBox.IsEnabled = true;
            InstallationCheckBox.IsEnabled = true;
            ExtensionCheckBox.IsEnabled = true;
            ModificationCheckBox.IsEnabled = true;

            // Type and Category
            ProjectTypeComboBox.IsEnabled = true;
            ProjectCategoryComboBox.IsEnabled = true;

            // Dates
            ProjectStartDatePicker.IsEnabled = true;
            ProjectEndDatePicker.IsEnabled = true;

            // Contact Information
            ProjectContactFirstNameTextBox.IsEnabled = true;
            ProjectContactLastNameTextBox.IsEnabled = true;
            ProjectPhoneTextBox.IsEnabled = true;
            ProjectEmailTextBox.IsEnabled = true;
            ProjectPositionTextBox.IsEnabled = true;
            ProjectContactComboBox.IsEnabled = true;
            // Maître d'oeuvre Section
            ManagerCompanyTextBox.IsEnabled = true;
            ManagerLastNameTextBox.IsEnabled = true;
            ManagerFirstNameTextBox.IsEnabled = true;
            ManagerPhoneTextBox.IsEnabled = true;
            ManagerEmailTextBox.IsEnabled = true;
            ManagerAddressTextBox.IsEnabled = true;
            // Controleur technique Section
            ControllerTextBox.IsEnabled = true;
            ControllerLastNameTextBox.IsEnabled = true;
            ControllerFirstNameTextBox.IsEnabled = true;
            ControllerPhoneTextBox.IsEnabled = true;
            ControllerEmailTextBox.IsEnabled = true;
            ControllerAddressTextBox.IsEnabled = true;
            ProjectWorkTextBox.IsEnabled = true;

            // Save Button
            AddProjectContactButton.IsEnabled = true;
            AddProjectButton.IsEnabled = true;
            COSSI_Checkbox.IsEnabled = true;
            MDE_Checkbox.IsEnabled = true;
            ETOSF_Checkbox.IsEnabled = true;
            ETCALO_Checkbox.IsEnabled = true;
            AUDIT_Checkbox.IsEnabled = true;
            Misc1_Checkbox.IsEnabled = true;
            AmendmentAmountTextBox.IsEnabled = true;
            AddMissionButton.IsEnabled = true;
        }
        private void ClearProjectFields()
        {
            ProjectWorkTextBox.Text = string.Empty;
            ProjectNameTextBox.Text = string.Empty;
            ProjectAddressTextBox.Text = string.Empty;
            ProjectPostalCodeTextBox.Text = string.Empty;
            ProjectCityTextBox.Text = string.Empty;
            ProjectTypeComboBox.Text = string.Empty;
            ProjectCategoryComboBox.Text = string.Empty;
            ProjectStartDatePicker.SelectedDate = null;
            ProjectEndDatePicker.SelectedDate = null;
            ProjectContactFirstNameTextBox.Text = string.Empty;
            ProjectContactLastNameTextBox.Text = string.Empty;
            ProjectPhoneTextBox.Text = string.Empty;
            ProjectEmailTextBox.Text = string.Empty;
            ProjectPositionTextBox.Text = string.Empty;
            ERPCheckBox.IsChecked = false;
            ERTCheckBox.IsChecked = false;
            IGHCheckBox.IsChecked = false;
            HabitationCheckBox.IsChecked = false;
            InstallationCheckBox.IsChecked = false;
            ModificationCheckBox.IsChecked = false;
            ExtensionCheckBox.IsChecked = false;
            ICPECheckBox.IsChecked = false;
            FileNumberTextBox.Text = string.Empty;
            ManagerCompanyComboBox.SelectedIndex = -1;
            ControllerCompanyComboBox.SelectedIndex = -1;
            // Dates (clear selected dates)
            ProjectStartDatePicker.SelectedDate = null;
            ProjectEndDatePicker.SelectedDate = null;

            // Contact Information
            ProjectContactFirstNameTextBox.Clear();
            ProjectContactLastNameTextBox.Clear();
            ProjectPhoneTextBox.Clear();
            ProjectEmailTextBox.Clear();
            ProjectPositionTextBox.Clear();

            // Maître d'oeuvre Section
            ManagerCompanyTextBox.Clear();
            ManagerLastNameTextBox.Clear();
            ManagerFirstNameTextBox.Clear();
            ManagerPhoneTextBox.Clear();
            ManagerEmailTextBox.Clear();
            ManagerAddressTextBox.Clear();

            // Controleur technique Section
            ControllerTextBox.Clear();
            ControllerLastNameTextBox.Clear();
            ControllerFirstNameTextBox.Clear();
            ControllerPhoneTextBox.Clear();
            ControllerEmailTextBox.Clear();
            ControllerAddressTextBox.Clear();
        }
        private void ClearProjectAllFields()
        {
            NewProjectCheckBox.IsChecked = false;
            // Address section
            ProjectAddressTextBox.Clear();
            ProjectPostalCodeTextBox.Clear();
            ProjectCityTextBox.Clear();
            FileNumberTextBox.Clear();
            ProjectWorkTextBox.Clear();
            // Project Type Checkboxes (uncheck all)
            ERPCheckBox.IsChecked = false;
            ERTCheckBox.IsChecked = false;
            IGHCheckBox.IsChecked = false;
            HabitationCheckBox.IsChecked = false;
            ICPECheckBox.IsChecked = false;

            // Type and Category (reset selections)
            ProjectTypeComboBox.SelectedIndex = -1; // No selection
            ProjectCategoryComboBox.SelectedIndex = -1; // No selection
            ManagerCompanyComboBox.SelectedIndex = -1;
            ControllerCompanyComboBox.SelectedIndex = -1;
            // Dates (clear selected dates)
            ProjectStartDatePicker.SelectedDate = null;
            ProjectEndDatePicker.SelectedDate = null;

            // Contact Information
            ProjectContactFirstNameTextBox.Clear();
            ProjectContactLastNameTextBox.Clear();

            ProjectPhoneTextBox.Clear();
            ProjectEmailTextBox.Clear();
            ProjectPositionTextBox.Clear();

            // Maître d'oeuvre Section
            ManagerCompanyTextBox.Clear();
            ManagerLastNameTextBox.Clear();
            ManagerFirstNameTextBox.Clear();
            ManagerPhoneTextBox.Clear();
            ManagerEmailTextBox.Clear();
            ManagerAddressTextBox.Clear();

            // Controleur technique Section
            ControllerTextBox.Clear();
            ControllerLastNameTextBox.Clear();
            ControllerFirstNameTextBox.Clear();
            ControllerPhoneTextBox.Clear();
            ControllerEmailTextBox.Clear();
            ControllerAddressTextBox.Clear();
        }
        private void MaitreOuvrageRadioButton_Checked(object sender, RoutedEventArgs e)
        {
            // Ensure ProjectComboBox exists first
            if (ProjectComboBox == null)
                return;

            string projectName = string.Empty;

            if (ProjectComboBox.SelectedItem != null)
            {
                projectName = ProjectComboBox.SelectedItem.ToString();
            }

            CreateProjectDetailsFile(projectName);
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
                string filePath = Path.Combine(detailsDirectory, $"Project_details.txt");

                // Get basic project information from UI controls
                string address = ProjectAddressTextBox.Text;
                // Split address into Rue and Complément (by comma)
                string[] addressParts = ProjectAddressTextBox.Text.Split(',');
                string rue = addressParts.Length > 0 ? addressParts[0].Trim() : "";
                string complement = addressParts.Length > 1 ? addressParts[1].Trim() : "";

                string postalCode = ProjectPostalCodeTextBox.Text;
                string city = ProjectCityTextBox.Text;
                string work = ProjectWorkTextBox.Text;

                // Get additional fields from UI
                string ClientName = ClientComboBox.Text;
                string projectType = ProjectTypeComboBox.Text;
                string projectCategory = ProjectCategoryComboBox.Text;
                string openingDate = ProjectStartDatePicker.SelectedDate?.ToString("yyyy-MM-dd") ?? "N/A";
                string deadline = ProjectEndDatePicker.SelectedDate?.ToString("yyyy-MM-dd") ?? "N/A";
                string fileNumber = FileNumberTextBox.Text;

                // Get Maître d'oeuvre information
                string managerCompany = ManagerCompanyComboBox.Text;
                string managerLastName = ManagerLastNameTextBox.Text;
                string managerFirstName = ManagerFirstNameTextBox.Text;
                string managerPhone = ManagerPhoneTextBox.Text;
                string managerEmail = ManagerEmailTextBox.Text;
                string managerAddress = ManagerAddressTextBox.Text;

                // Get Controleur technique information
                string controllerCompany = ControllerCompanyComboBox.Text;
                string controllerLastName = ControllerLastNameTextBox.Text;
                string controllerFirstName = ControllerFirstNameTextBox.Text;
                string controllerPhone = ControllerPhoneTextBox.Text;
                string controllerEmail = ControllerEmailTextBox.Text;
                string controllerAddress = ControllerAddressTextBox.Text;

                // ----------------------------
                // Determine Owner Information
                // ----------------------------
                string ownerName = "";
                string ownerAddress = "";
                string ownerCity = "";
                string ownerPostalCode = "";
                string ownerPhone = "";
                string ownerEmail = "";
                string ownerRue = "";
                string ownerComplement = "";

                if (MaitreOuvrageRadioButton.IsChecked == true) // From Client
                {
                    ownerName = ClientComboBox.Text;
                    ownerAddress = AddressTextBox.Text;
                    ownerCity = CityTextBox.Text;
                    ownerPostalCode = PostalCodeTextBox.Text;
                    ownerPhone = PhoneTextBox.Text;
                    ownerEmail = EmailTextBox.Text;

                    // Split Rue & Complement from ownerAddress
                    string[] parts = ownerAddress.Split(',');
                    ownerRue = parts.Length > 0 ? parts[0].Trim() : "";
                    ownerComplement = parts.Length > 1 ? parts[1].Trim() : "";
                }
                else if (MaitreOuvrageProjectRadioButton.IsChecked == true) // From Project
                {
                    ownerName = ProjectComboBox.Text;
                    ownerAddress = ProjectAddressTextBox.Text;
                    ownerCity = ProjectCityTextBox.Text;
                    ownerPostalCode = ProjectPostalCodeTextBox.Text;
                    ownerPhone = ProjectPhoneTextBox.Text;
                    ownerEmail = ProjectEmailTextBox.Text;

                    // Split Rue & Complement from ownerAddress
                    string[] parts = ownerAddress.Split(',');
                    ownerRue = parts.Length > 0 ? parts[0].Trim() : "";
                    ownerComplement = parts.Length > 1 ? parts[1].Trim() : "";
                }

                // else keep them empty if no radio selected
                string installationState = InstallationCheckBox.IsChecked == true ? "1" : "0";
                string extensionState = ExtensionCheckBox.IsChecked == true ? "1" : "0";
                string modificationState = ModificationCheckBox.IsChecked == true ? "1" : "0";
                // Create the file content with all details
                string fileContent = $@"Project Name: {projectName}
ProjectAddress: {address}
Rue: {rue}
Complement: {complement}
ProjectPostalCode: {postalCode}
ProjectCity: {city}
Work: {work}
ProjectType: {projectType}
ProjectCategory: {projectCategory}
OpeningDate: {openingDate}
Deadline: {deadline}
FileNumber: {fileNumber}
ClientName: {ClientName}

OwnerName: {ownerName}
OwnerAddress: {ownerAddress}
OwnerRue: {ownerRue}
OwnerComplement: {ownerComplement}
OwnerCity: {ownerCity}
OwnerPostalCode: {ownerPostalCode}
OwnerPhone: {ownerPhone}
OwnerEmail: {ownerEmail}

ManagerCompany: {managerCompany}
ManagerLastName: {managerLastName}
ManagerFirstName: {managerFirstName}
ManagerPhone: {managerPhone}
ManagerEmail: {managerEmail}
ManagerAddress: {managerAddress}

ControllerCompany: {controllerCompany}
ControllerLastName: {controllerLastName}
ControllerFirstName: {controllerFirstName}
ControllerPhone: {controllerPhone}
ControllerEmail: {controllerEmail}
ControllerAddress: {controllerAddress}

InstallationNeuve: {installationState}
Extension: {extensionState}
Modification: {modificationState}
Generated on: {DateTime.Now:yyyy-MM-dd HH:mm:ss}";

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

        private void MissionCheckbox_Checked(object sender, RoutedEventArgs e)
        {
            if (sender is CheckBox checkbox)
            {
                // Enable Amount and Hours TextBoxes
                string baseName = checkbox.Name.Replace("_Checkbox", "");
                if (FindName(baseName + "_AmountTextBox") is TextBox amountTextBox)
                    amountTextBox.IsEnabled = true;
                if (FindName(baseName + "_HoursTextBox") is TextBox hoursTextBox)
                    hoursTextBox.IsEnabled = true;

                // Special case for DIVERS (Misc1) checkbox - enable LabelMission
                if (checkbox.Name == "Misc1_Checkbox")
                {
                    LabelMission.IsEnabled = true;
                }

                UpdateProjectAmount();
                UpdateProjectHours();
            }
        }
        //private void SaveMissionButton_Click(object sender, RoutedEventArgs e)
        //{
        //    try
        //    {
        //        if (ClientComboBox.SelectedItem == null || ProjectComboBox.SelectedItem == null)
        //        {
        //            MessageBox.Show("Please select both a client and a project first.", "Selection Required",
        //                          MessageBoxButton.OK, MessageBoxImage.Warning);
        //            return;
        //        }

        //        string clientName = ClientComboBox.SelectedItem.ToString();
        //        string projectName = ProjectComboBox.SelectedItem.ToString();

        //        string connectionString = $"Data Source={_selectedDbPath};Version=3;";
        //        SaveMissionDetails(connectionString, projectName, clientName);

        //        MessageBox.Show($"Mission details saved successfully for {projectName}", "Success",
        //                      MessageBoxButton.OK, MessageBoxImage.Information);


        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show($"Error saving mission details: {ex.Message}", "Error",
        //                      MessageBoxButton.OK, MessageBoxImage.Error);
        //    }
        //}
        private void ResetMissionFields()
        {
            // Left Column (COSSI, ETOSF, AUDIT)
            COSSI_Checkbox.IsChecked = false;
            COSSI_AmountTextBox.Clear();
            COSSI_HoursTextBox.Clear();

            ETOSF_Checkbox.IsChecked = false;
            ETOSF_AmountTextBox.Clear();
            ETOSF_HoursTextBox.Clear();

            AUDIT_Checkbox.IsChecked = false;
            AUDIT_AmountTextBox.Clear();
            AUDIT_HoursTextBox.Clear();

            // Right Column (MOE, ETCALO, DIVERS)
            MDE_Checkbox.IsChecked = false;
            MDE_AmountTextBox.Clear();
            MDE_HoursTextBox.Clear();

            ETCALO_Checkbox.IsChecked = false;
            ETCALO_AmountTextBox.Clear();
            ETCALO_HoursTextBox.Clear();

            Misc1_Checkbox.IsChecked = false;
            Misc1_AmountTextBox.Clear();
            Misc1_HoursTextBox.Clear();

            // Totals Section
            InitialAmountTextBox.Clear();
            AmendmentAmountTextBox.Clear();
            FinalAmountTextBox.Clear();
            PlannedHoursTextBox.Clear();

            // Keep controls disabled (optional, since they already are)
            AddMissionButton.IsEnabled = false;
        }
        private void MissionCheckbox_Unchecked(object sender, RoutedEventArgs e)
        {
            if (sender is CheckBox checkbox)
            {
                // Disable and clear Amount and Hours TextBoxes
                string baseName = checkbox.Name.Replace("_Checkbox", "");
                if (FindName(baseName + "_AmountTextBox") is TextBox amountTextBox)
                {
                    amountTextBox.IsEnabled = false;
                    amountTextBox.Text = "";
                }
                if (FindName(baseName + "_HoursTextBox") is TextBox hoursTextBox)
                {
                    hoursTextBox.IsEnabled = false;
                    hoursTextBox.Text = "";
                }
                if (checkbox.Name == "Misc1_Checkbox")
                {
                    LabelMission.IsEnabled = false;
                    LabelMission.Text = "";
                }
                UpdateProjectAmount();
                UpdateProjectHours();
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

        private void SaveMissionDetails(SQLiteConnection connection, string projectName, string clientName)
        {
            try
            {
                string insertQuery = @"
INSERT OR REPLACE INTO Missions (
    Id,
    ProjectName, 
    ClientName,
    MissionType, 
    Amount, 
    Hours, 
    AmendmentAmount, 
    FinalAmount, 
    PlannedHours
) VALUES (
    (SELECT Id FROM Missions 
     WHERE ProjectName = @ProjectName 
     AND ClientName = @ClientName 
     AND MissionType = @MissionType),
    @ProjectName, 
    @ClientName,
    @MissionType, 
    @Amount, 
    @Hours, 
    @AmendmentAmount, 
    @FinalAmount, 
    @PlannedHours
);";

                var missionTypes = new[] { "COSSI", "MDE", "AUDIT", "ETOSF", "ETCALO", "MISC1" };
                var checkboxes = new[] { COSSI_Checkbox, MDE_Checkbox, AUDIT_Checkbox, ETOSF_Checkbox, ETCALO_Checkbox, Misc1_Checkbox };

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
                        double amount = 0;
                        int hours = 0;

                        if (amountDict.TryGetValue(type, out var amountBox))
                            double.TryParse(amountBox.Text, out amount);
                        if (hoursDict.TryGetValue(type, out var hoursBox))
                            int.TryParse(hoursBox.Text, out hours);

                        using var insertCmd = new SQLiteCommand(insertQuery, connection); // Changed 'conn' to 'connection'
                        insertCmd.Parameters.AddWithValue("@ProjectName", projectName);
                        insertCmd.Parameters.AddWithValue("@ClientName", clientName);
                        insertCmd.Parameters.AddWithValue("@MissionType", type);
                        insertCmd.Parameters.AddWithValue("@Amount", amount);
                        insertCmd.Parameters.AddWithValue("@Hours", hours);
                        insertCmd.Parameters.AddWithValue("@AmendmentAmount", amendment);
                        insertCmd.Parameters.AddWithValue("@FinalAmount", finalAmount);
                        insertCmd.Parameters.AddWithValue("@PlannedHours", totalHours);

                        insertCmd.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error saving missions: " + ex.Message, "Database Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
                throw;
            }
        }
        private async Task SaveLabelMissionAsync(SQLiteConnection connection, string clientName, string projectName)
        {
            try
            {
                string labelText = LabelMission.Text;

                string createTable = @"
CREATE TABLE IF NOT EXISTS LabelMissions (
    Id INTEGER PRIMARY KEY AUTOINCREMENT,
    ClientName TEXT NOT NULL,
    ProjectName TEXT NOT NULL,
    LabelText TEXT,
    CreatedDate DATETIME DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(ClientName, ProjectName) ON CONFLICT REPLACE
);";

                using (var command = new SQLiteCommand(createTable, connection))
                {
                    await command.ExecuteNonQueryAsync();
                }

                string insertQuery = @"
INSERT OR REPLACE INTO LabelMissions (ClientName, ProjectName, LabelText)
VALUES (@ClientName, @ProjectName, @LabelText)";

                using (var command = new SQLiteCommand(insertQuery, connection))
                {
                    command.Parameters.AddWithValue("@ClientName", clientName);
                    command.Parameters.AddWithValue("@ProjectName", projectName);
                    command.Parameters.AddWithValue("@LabelText", labelText);
                    await command.ExecuteNonQueryAsync();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saving label mission: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
                throw;
            }
        }
        private async Task LoadLabelMissionAsync()
        {
            if (ClientComboBox.SelectedItem == null || ProjectComboBox.SelectedItem == null)
                return;

            string clientName = ClientComboBox.SelectedItem.ToString();
            string projectName = ProjectComboBox.SelectedItem.ToString();

            try
            {
                using (var connection = GetConnection())
                {
                    await connection.OpenAsync();

                    string query = "SELECT LabelText FROM LabelMissions WHERE ClientName = @ClientName AND ProjectName = @ProjectName";

                    using (var command = new SQLiteCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@ClientName", clientName);
                        command.Parameters.AddWithValue("@ProjectName", projectName);

                        var result = await command.ExecuteScalarAsync();
                        if (result != null)
                        {
                            LabelMission.Text = result.ToString();
                        }
                        else
                        {
                            LabelMission.Text = string.Empty;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading label mission: {ex.Message}", "Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        private void LoadMissions(string projectName, string clientName)
        {
            try
            {
                if (string.IsNullOrEmpty(projectName) || string.IsNullOrEmpty(clientName)) return;

                ClearMissionInputs();

                string connectionString = $"Data Source={_selectedDbPath};Version=3;";

                var checkboxes = new Dictionary<string, CheckBox>
        {
            { "COSSI", COSSI_Checkbox },
            { "MDE", MDE_Checkbox },
            { "AUDIT", AUDIT_Checkbox },
            { "ETOSF", ETOSF_Checkbox },
            { "ETCALO", ETCALO_Checkbox },
            { "MISC1", Misc1_Checkbox }
        };

                var amountTextBoxes = new Dictionary<string, TextBox>
        {
            { "COSSI", COSSI_AmountTextBox },
            { "MDE", MDE_AmountTextBox },
            { "AUDIT", AUDIT_AmountTextBox },
            { "ETOSF", ETOSF_AmountTextBox },
            { "ETCALO", ETCALO_AmountTextBox },
            { "MISC1", Misc1_AmountTextBox }
        };

                var hoursTextBoxes = new Dictionary<string, TextBox>
        {
            { "COSSI", COSSI_HoursTextBox },
            { "MDE", MDE_HoursTextBox },
            { "AUDIT", AUDIT_HoursTextBox },
            { "ETOSF", ETOSF_HoursTextBox },
            { "ETCALO", ETCALO_HoursTextBox },
            { "MISC1", Misc1_HoursTextBox }
        };

                using var conn = new SQLiteConnection(connectionString);
                conn.Open();

                string query = @"
SELECT 
    MissionType, 
    Amount, 
    Hours, 
    AmendmentAmount, 
    FinalAmount, 
    PlannedHours
FROM Missions 
WHERE ProjectName = @ProjectName 
AND ClientName = @ClientName";

                using var cmd = new SQLiteCommand(query, conn);
                cmd.Parameters.AddWithValue("@ProjectName", projectName);
                cmd.Parameters.AddWithValue("@ClientName", clientName);

                using var reader = cmd.ExecuteReader();
                bool amendmentSet = false, plannedHoursSet = false, finalAmountSet = false;

                while (reader.Read())
                {
                    string missionType = reader["MissionType"].ToString();
                    string amountStr = reader["Amount"].ToString();
                    string hoursStr = reader["Hours"].ToString();

                    if (checkboxes.ContainsKey(missionType))
                    {
                        checkboxes[missionType].IsChecked = true;

                        if (amountTextBoxes.TryGetValue(missionType, out var amtBox))
                            amtBox.Text = amountStr;
                        if (hoursTextBoxes.TryGetValue(missionType, out var hrsBox))
                            hrsBox.Text = hoursStr;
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
                MessageBox.Show("Error loading missions: " + ex.Message, "Database Error",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ClearMissionInputs()
        {
            // Clear all checkboxes
            COSSI_Checkbox.IsChecked = false;
            MDE_Checkbox.IsChecked = false;
            AUDIT_Checkbox.IsChecked = false;
            ETOSF_Checkbox.IsChecked = false;
            ETCALO_Checkbox.IsChecked = false;
            Misc1_Checkbox.IsChecked = false;

            // Clear all amount fields
            COSSI_AmountTextBox.Text = "";
            MDE_AmountTextBox.Text = "";
            AUDIT_AmountTextBox.Text = "";
            ETOSF_AmountTextBox.Text = "";
            ETCALO_AmountTextBox.Text = "";
            Misc1_AmountTextBox.Text = "";

            // Clear all hours fields
            COSSI_HoursTextBox.Text = "";
            MDE_HoursTextBox.Text = "";
            AUDIT_HoursTextBox.Text = "";
            ETOSF_HoursTextBox.Text = "";
            ETCALO_HoursTextBox.Text = "";
            Misc1_HoursTextBox.Text = "";

            // Clear global fields
            AmendmentAmountTextBox.Text = "";
            FinalAmountTextBox.Text = "";
            PlannedHoursTextBox.Text = "";
        }
        private void AddContactButton_Click(object sender, RoutedEventArgs e)
        {
            // Only handle contact-related controls here
            ContactFirstNamePanel.Visibility = Visibility.Visible;
            ContactFirstNameTextBox.Visibility = Visibility.Visible;ContactLastNamePanel.Visibility = Visibility.Visible;
            ContactLastNameTextBox.Visibility = Visibility.Visible;
            ContactFirstNameTextBox.IsEnabled = true;
            ContactLastNameTextBox.IsEnabled = true;
            ContactComboBox.Visibility = Visibility.Collapsed;
            ContactComboPanel.Visibility = Visibility.Collapsed;

            // Clear contact fields
            ContactFirstNameTextBox.Text = string.Empty;
            ContactLastNameTextBox.Text = string.Empty;
            PhoneTextBox.Text = string.Empty;
            EmailTextBox.Text = string.Empty;
            PositionTextBox.Text = string.Empty;

            // Enable contact info fields
            PhoneTextBox.IsEnabled = true;
            EmailTextBox.IsEnabled = true;
            PositionTextBox.IsEnabled = true;

            // Force immediate UI update
            Dispatcher.Invoke(() => { }, DispatcherPriority.Render);
        }

        // Add this to your constructor or initialization method
        private void InitializeComboBoxes()
        {
            // Populate Category ComboBox
            ProjectCategoryComboBox.ItemsSource = new List<string> { "1", "2", "3", "4", "5" };



        }
        private void SaveSelections()
        {
            List<string> lines = new List<string>();

            // Checkboxes
            if (ERPCheckBox.IsChecked == true)
                lines.Add(ERPCheckBox.Content.ToString());
            if (ERTCheckBox.IsChecked == true)
                lines.Add(ERTCheckBox.Content.ToString());
            if (IGHCheckBox.IsChecked == true)
                lines.Add(IGHCheckBox.Content.ToString());
            if (HabitationCheckBox.IsChecked == true)
                lines.Add(HabitationCheckBox.Content.ToString());
            if (ICPECheckBox.IsChecked == true)
                lines.Add(ICPECheckBox.Content.ToString());

            // If combobox has a selection, save it also
            if (ProjectTypeComboBox.SelectedItem != null)
            {
                string selectedType = (ProjectTypeComboBox.SelectedItem as ComboBoxItem)?.Content.ToString()
                                      ?? ProjectTypeComboBox.SelectedItem.ToString();
                lines.Add("Selected Type: " + selectedType);
            }

            // Save to file (overwrite existing)
            File.WriteAllLines(filePath, lines);
        }

        // Checked event handler
        private void ERPCheckboxes_Checked(object sender, RoutedEventArgs e)
        {
            SaveSelections();
        }

        // Unchecked event handler
        private void ERPCheckboxes_Unchecked(object sender, RoutedEventArgs e)
        {
            SaveSelections();
        }

        // Handle Category selection change
        private void ProjectCategoryComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (ProjectCategoryComboBox.SelectedItem == null) return;

            var selectedCategory = ProjectCategoryComboBox.SelectedItem.ToString();
            var typeOptions = new List<string>();

            if (selectedCategory == "5")
            {
                typeOptions = new List<string> { "J", "L", "M", "N", "O", "P", "R", "S", "T", "U",
                                       "V", "W", "X", "Y", "GA", "OA", "PA", "EF", "SG", "REF", "PS", "PO" };
            }
            else
            {
                typeOptions = new List<string> { "J", "L", "M", "N", "O", "P", "R", "S", "T", "U",
                                       "V", "W", "X", "Y", "CTS", "EF", "GA", "OA", "PA", "PS", "REF", "SG", "ERP" };
            }

            ProjectTypeComboBox.ItemsSource = typeOptions;
        }
        private void LoadContactsForSelectedClient()
        {
            if (ClientComboBox.SelectedItem == null)
                return;

            string selectedClientName = ClientComboBox.SelectedItem.ToString();

            ContactComboBox.Items.Clear();

            using (var connection = GetConnection())
            {
                try
                {
                    connection.Open();

                    string query = "SELECT ContactName FROM Contacts WHERE ClientName = @ClientName";

                    using (var command = new SQLiteCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@ClientName", selectedClientName);

                        using (var reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                string contactName = reader["ContactName"]?.ToString();
                                if (!string.IsNullOrEmpty(contactName))
                                {
                                    ContactComboBox.Items.Add(contactName);
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error loading contacts: " + ex.Message);
                }
            }

            // Optional: Select the first contact by default
            if (ContactComboBox.Items.Count > 0)
            {
                ContactComboBox.SelectedIndex = 0;
            }
        }

    }
}

