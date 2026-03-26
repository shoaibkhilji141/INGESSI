using System;
using System.IO;
using System.Windows;
using System.Windows.Input;
using MessageBox = System.Windows.MessageBox;
using KeyEvenArgs= System.Windows.Forms.KeyEventArgs;

namespace French
{
    /// <summary>
    /// Interaction logic for InputDialog.xaml
    /// </summary>
    public partial class InputDialog : Window
    {
        public string Nom { get; private set; }
        public string Organisme { get; private set; }
        public string Fonction { get; private set; }

        public InputDialog()
        {
            InitializeComponent();
            // Set focus to the first textbox when window loads
            Loaded += (s, e) => NomTextBox.Focus();
        }

        private void Ok_Click(object sender, RoutedEventArgs e)
        {
            // Get data from textboxes
            Nom = NomTextBox.Text.Trim();
            Organisme = OrganismeTextBox.Text.Trim();
            Fonction = FonctionTextBox.Text.Trim();

            // Validate that all fields are filled
            if (string.IsNullOrWhiteSpace(Nom) || string.IsNullOrWhiteSpace(Organisme) || string.IsNullOrWhiteSpace(Fonction))
            {
                MessageBox.Show("Veuillez remplir tous les champs.", "Erreur de validation",
                              MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            // Save data to file
            SaveToFile();
            PVRT pVRT = new PVRT();
            pVRT.PopulateParticipantsGrid();

            // Clear textboxes for new entry
            ClearTextboxes();

            // Show success message
            MessageBox.Show("Participant ajouté avec succès! Vous pouvez ajouter un autre participant ou cliquer sur Annuler pour fermer.",
                          "Succès", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void SaveToFile()
        {
            try
            {
                // Get the project's executable directory
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string filePath = Path.Combine(projectDirectory, "Project_Owner.txt");

                // Create the file content
                string fileContent = $@"Nom: {Nom}
Organisme: {Organisme}
Fonction: {Fonction}
Ajouté le: {DateTime.Now:dd/MM/yyyy HH:mm:ss}
------------------------------";

                // Append to file (creates file if it doesn't exist)
                File.AppendAllText(filePath, fileContent + Environment.NewLine + Environment.NewLine);

                Console.WriteLine($"Données sauvegardées dans: {filePath}");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur lors de la sauvegarde des données: {ex.Message}", "Erreur",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ClearTextboxes()
        {
            NomTextBox.Text = string.Empty;
            OrganismeTextBox.Text = string.Empty;
            FonctionTextBox.Text = string.Empty;

            // Set focus back to the first textbox for convenience
            NomTextBox.Focus();
        }

        private void Cancel_Click(object sender, RoutedEventArgs e)
        {
            // Close the dialog when Cancel is clicked
            this.DialogResult = false;
            this.Close();
        }

        // Handle Enter key press to trigger OK button
        private void TextBox_KeyDown(object sender, System.Windows.Input.KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                Ok_Click(sender, e);
            }
        }
    }
}