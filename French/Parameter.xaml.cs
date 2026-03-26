using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Data.SQLite;
using MessageBox = System.Windows.MessageBox;
using Application = System.Windows.Application;
using UserControl = System.Windows.Controls.UserControl;

namespace French
{
    public partial class Parameter : UserControl
    {
        private MainWindow mainWindow;
        private MainControlSetting _mainControlSetting;

        private const string RootFolderPathFileName = "RootFolderPath.txt";
        private static readonly string[] AffairesSubfolders = new[]
        {
            "Attestation Remise DO SSI",
            "Divers",
            "HOTEL THERMAL DU PARC - USSAT LES BAINS (09)",
            "pilote C250i",
            "Type GA",
            "Type IGH",
            "Type J",
            "Type L",
            "Type M",
            "Type N",
            "Type O",
            "Type P",
            "Type R",
            "Type S",
            "Type T",
            "Type U",
            "Type V",
            "Type W",
            "Type X",
            "Type Y",
            "Type OA",
            "Type PA",
            "Type OF"
        };

        public Parameter()
        {
            InitializeComponent();
            Loaded += (s, e) =>
            {
                mainWindow = Window.GetWindow(this) as MainWindow;
                RefreshTemplateButtonState();
            };
            IsVisibleChanged += (s, e) =>
            {
                if (IsVisible)
                    RefreshTemplateButtonState();
            };
        }

        /// <summary>
        /// Maps the project type from Information (e.g. "V", "GA") to the existing Affaires folder name (e.g. "Type V", "Type GA")
        /// so that documents use the folders created by RootButton (AffairesSubfolders).
        /// </summary>
        private static string ResolveTypeFolderName(string projectType)
        {
            if (string.IsNullOrWhiteSpace(projectType)) return "Divers";
            string trimmed = projectType.Trim();
            foreach (char c in Path.GetInvalidFileNameChars())
                trimmed = trimmed.Replace(c.ToString(), "");
            trimmed = System.Text.RegularExpressions.Regex.Replace(trimmed.Trim(), @"\s+", " ");
            if (string.IsNullOrEmpty(trimmed)) return "Divers";

            // Exact match: use existing folder name as-is (e.g. "Type V", "Divers")
            var match = AffairesSubfolders.FirstOrDefault(f => string.Equals(f, trimmed, StringComparison.OrdinalIgnoreCase));
            if (match != null) return match;

            // "Type X" form: e.g. "V" -> "Type V", "GA" -> "Type GA"
            match = AffairesSubfolders.FirstOrDefault(f => string.Equals(f, "Type " + trimmed, StringComparison.OrdinalIgnoreCase));
            if (match != null) return match;

            // Folder ends with " " + type (e.g. "Type V" ends with " V")
            match = AffairesSubfolders.FirstOrDefault(f => f.EndsWith(" " + trimmed, StringComparison.OrdinalIgnoreCase));
            if (match != null) return match;

            // Fallback: prefer "Type " + trimmed to match standard type folders
            return "Type " + trimmed;
        }

        /// <summary>
        /// Enables TemplateButton when a project is selected in Information (ProjectDetails file has Project Name and ProjectType).
        /// </summary>
        public void RefreshTemplateButtonState()
        {
            var details = ParseProjectDetails();
            bool hasProject = details.TryGetValue("Project Name", out string projectName) && !string.IsNullOrWhiteSpace(projectName)
                && details.TryGetValue("ProjectType", out string projectType) && !string.IsNullOrWhiteSpace(projectType);
            TemplateButton.IsEnabled = hasProject;
        }

        private void CCFTab_Click(object sender, RoutedEventArgs e)
        {
            if (mainWindow != null)
            {
                mainWindow.btnBack.Visibility = Visibility.Visible;

                if (_mainControlSetting == null)
                {
                    _mainControlSetting = new MainControlSetting
                    {
                        HorizontalAlignment = System.Windows.HorizontalAlignment.Stretch,
                        VerticalAlignment = VerticalAlignment.Stretch
                    };
                }

                mainWindow.MainContentFrame.Content = _mainControlSetting;
            }
        }

        private void RepertoireButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Use OpenFileDialog as folder picker
                var dialog = new Microsoft.Win32.OpenFileDialog();
                dialog.ValidateNames = false;
                dialog.CheckFileExists = false;
                dialog.CheckPathExists = true;
                dialog.FileName = "Select Folder";

                bool? result = dialog.ShowDialog();

                if (result == true)
                {
                    string selectedDirectory = Path.GetDirectoryName(dialog.FileName);

                    if (string.IsNullOrEmpty(selectedDirectory))
                    {
                        MessageBox.Show(
                            "Aucun répertoire sélectionné.",
                            "Erreur",
                            MessageBoxButton.OK,
                            MessageBoxImage.Warning);
                        return;
                    }

                    // Parse project details to get folder name
                    var projectDetails = ParseProjectDetails();

                    // Extract required information
                    string clientName = projectDetails.ContainsKey("ClientName") ? projectDetails["ClientName"] : "";
                    string projectName = projectDetails.ContainsKey("Project Name") ? projectDetails["Project Name"] : "";
                    string projectType = projectDetails.ContainsKey("ProjectType") ? projectDetails["ProjectType"] : "Unknown";

                    // Validate that we have the required information
                    if (string.IsNullOrWhiteSpace(clientName) || string.IsNullOrWhiteSpace(projectName) || string.IsNullOrWhiteSpace(projectType))
                    {
                        MessageBox.Show(
                            "Impossible de trouver le nom du client, le nom du projet ou le type de projet dans le fichier ProjectDetails.txt",
                            "Information manquante",
                            MessageBoxButton.OK,
                            MessageBoxImage.Warning);
                        return;
                    }

                    // Create folder structure: {SelectedDirectory}/Type {ProjectType}/{ClientName}-{Project Name}/DOSSI/
                    string projectTypeFolder = $"Type {projectType}";
                    string clientProjectFolder = $"{clientName}-{projectName}";

                    // Remove invalid characters from folder names
                    foreach (char invalidChar in Path.GetInvalidFileNameChars())
                    {
                        projectTypeFolder = projectTypeFolder.Replace(invalidChar.ToString(), "");
                        clientProjectFolder = clientProjectFolder.Replace(invalidChar.ToString(), "");
                    }

                    // Trim any extra spaces and replace multiple spaces with single space
                    projectTypeFolder = System.Text.RegularExpressions.Regex.Replace(projectTypeFolder.Trim(), @"\s+", " ");
                    clientProjectFolder = System.Text.RegularExpressions.Regex.Replace(clientProjectFolder.Trim(), @"\s+", " ");

                    // Create the full path for the new folder structure
                    string projectTypePath = Path.Combine(selectedDirectory, projectTypeFolder);
                    string clientProjectPath = Path.Combine(projectTypePath, clientProjectFolder);
                    string finalProjectPath = Path.Combine(clientProjectPath, "DOSSI");

                    try
                    {
                        // Check if final project folder already exists
                        if (Directory.Exists(finalProjectPath))
                        {
                            MessageBoxResult messageResult = MessageBox.Show(
                                $"Le dossier du projet existe déjà. Voulez-vous l'utiliser?",
                                "Dossier existant",
                                MessageBoxButton.YesNo,
                                MessageBoxImage.Question);

                            if (messageResult == MessageBoxResult.No)
                            {
                                return;
                            }
                        }
                        else
                        {
                            // Create the directory structure
                            Directory.CreateDirectory(finalProjectPath);

                            MessageBox.Show(
                                $"Structure de dossiers créée avec succès : {finalProjectPath}",
                                "Succès",
                                MessageBoxButton.OK,
                                MessageBoxImage.Information);
                        }

                        // Create SSI subfolders structure
                        CreateSSISubfolders(finalProjectPath);

                        // Save the selected path to Directory.txt in ProjectDirectory
                        SaveDirectoryToFile(finalProjectPath);

                    }
                    catch (UnauthorizedAccessException)
                    {
                        MessageBox.Show(
                            "Accès refusé. Vous n'avez pas les permissions nécessaires pour créer un dossier dans cet emplacement.",
                            "Erreur de permission",
                            MessageBoxButton.OK,
                            MessageBoxImage.Error);
                    }
                    catch (PathTooLongException)
                    {
                        MessageBox.Show(
                            "Le chemin d'accès est trop long. Veuillez choisir un emplacement avec un chemin plus court.",
                            "Chemin trop long",
                            MessageBoxButton.OK,
                            MessageBoxImage.Error);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(
                            $"Erreur lors de la création du dossier : {ex.Message}",
                            "Erreur",
                            MessageBoxButton.OK,
                            MessageBoxImage.Error);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Erreur lors de la sélection du répertoire : {ex.Message}",
                    "Erreur",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
        }

        private Dictionary<string, string> ParseProjectDetails()
        {
            var details = new Dictionary<string, string>();
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string detailsDirectory = Path.Combine(projectDirectory, "ProjectDetails");

                // Create directory if it doesn't exist
                if (!Directory.Exists(detailsDirectory))
                {
                    Directory.CreateDirectory(detailsDirectory);
                    Debug.WriteLine("ProjectDetails directory created");
                    return details;
                }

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
                            details[key] = value;
                        }
                    }
                    Debug.WriteLine($"Successfully parsed {details.Count} project details");
                }
                else
                {
                    Debug.WriteLine("No Project_details.txt file found");
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error parsing project details: {ex.Message}");
            }
            return details;
        }

        private void CreateSSISubfolders(string parentFolderPath)
        {
            try
            {
                // List of all SSI subfolders with their codes and names - UPDATED TO MATCH DOSSI XAML
                var ssiSubfolders = new List<(string Code, string Name)>
        {
            ("A1", "Présentation du SSI"),
            ("B2", "Listes des matériels du SSI installé"),
            ("C3", "Consignes pour l'exploitation du SSI"),
            ("D4", "Plans des Zones de Détection (ZD)"),
            ("E5", "Plans des Zones de mise en sécurité (ZS)"),
            ("F6", "Plans de recolement détection"),
            ("G7", "Plans de recolement SMSI"),
            ("H8", "Plans du SSS"),
            ("I9", "Corrélation entre ZD et ZS telles que réalisées"),
            ("J10", "Corrélation entre ZS et DCT telles que réalisées"),
            ("K11", "Schémas unifilaires du SSI installés"),
            ("L12", "Listing de programmation ECS"),
            ("M13", "Listing de programmation CMSI"),
            ("N14", "Plans d'implantation SSI"), // Updated
            ("O15", "Notice technique SSI"), // Updated
            ("P16", "Procès-verbal de réception SSI"), // Updated
            ("Q17", "Rapport d'essais SSI"), // Updated
            ("R18", "Rapport de vérification SSI"), // Updated
            ("S19", "Fiche d'entretien SSI"), // Updated
            ("T20", "Plan de maintenance SSI"), // Updated
            ("U21", "Notices d'exploitation et maintenance"),
            ("V22", "Justificatif de conformité des équipements"),
            ("W23", "Justificatifs d'associativité des équipements"),
            ("X24", "Rapport d'essais par autocontrole") // Updated
        };

                // Create all subfolders directly in the DOSSI folder
                foreach (var folder in ssiSubfolders)
                {
                    string folderName = $"{folder.Code} - {folder.Name}";
                    string folderPath = Path.Combine(parentFolderPath, folderName);

                    Directory.CreateDirectory(folderPath);
                    Debug.WriteLine($"Created folder: {folderPath}");
                }

                MessageBox.Show(
                    $"Dossier SSI créé avec succès avec {ssiSubfolders.Count} sous-dossiers",
                    "Succès",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Erreur lors de la création des sous-dossiers SSI : {ex.Message}",
                    "Erreur",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
        }

        private void SaveDirectoryToFile(string directoryPath)
        {
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string directoryFile = Path.Combine(projectDirectory, "Directory.txt");

                // Normalize the directory path for comparison
                string normalizedNewPath = Path.GetFullPath(directoryPath).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);

                List<string> existingLines = new List<string>();

                // Read existing lines if file exists
                if (File.Exists(directoryFile))
                {
                    existingLines = File.ReadAllLines(directoryFile)
                                       .Where(line => !string.IsNullOrWhiteSpace(line))
                                       .Select(line => line.Trim()) // Trim each line
                                       .ToList();

                    Debug.WriteLine($"Found {existingLines.Count} existing lines in Directory.txt");
                }

                // Check if the directory already exists in the file
                bool directoryExists = false;
                for (int i = 0; i < existingLines.Count; i++)
                {
                    string existingLine = existingLines[i];
                    if (!string.IsNullOrEmpty(existingLine))
                    {
                        try
                        {
                            string normalizedExistingPath = Path.GetFullPath(existingLine).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                            if (normalizedExistingPath.Equals(normalizedNewPath, StringComparison.OrdinalIgnoreCase))
                            {
                                // Directory already exists, we'll overwrite this line later
                                directoryExists = true;
                                Debug.WriteLine($"Directory already exists in file: {normalizedExistingPath}");
                                break;
                            }
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine($"Error processing line '{existingLine}': {ex.Message}");
                            // Keep the invalid line as is
                        }
                    }
                }

                if (directoryExists)
                {
                    // Overwrite the existing line with the new path
                    for (int i = 0; i < existingLines.Count; i++)
                    {
                        string existingLine = existingLines[i];
                        if (!string.IsNullOrEmpty(existingLine))
                        {
                            try
                            {
                                string normalizedExistingPath = Path.GetFullPath(existingLine).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                                if (normalizedExistingPath.Equals(normalizedNewPath, StringComparison.OrdinalIgnoreCase))
                                {
                                    existingLines[i] = directoryPath; // Replace with the new path
                                    break;
                                }
                            }
                            catch
                            {
                                // If we can't process this line, leave it as is
                            }
                        }
                    }

                    // Write all lines back to the file with proper line breaks
                    File.WriteAllLines(directoryFile, existingLines);

                    Debug.WriteLine($"Directory path updated in: {directoryFile}");
                    Debug.WriteLine($"Updated content: {directoryPath}");

                    MessageBox.Show(
                        $"Chemin du dossier mis à jour avec succès!",
                        "Mise à jour réussie",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);
                }
                else
                {
                    // Append the new directory path with new line
                    using (StreamWriter sw = new StreamWriter(directoryFile, true))
                    {
                        sw.WriteLine(directoryPath); // WriteLine automatically adds new line
                    }

                    Debug.WriteLine($"Directory path appended to: {directoryFile}");
                    Debug.WriteLine($"Appended content: {directoryPath}");
                    var mainWindow = Application.Current.Windows.OfType<MainWindow>().FirstOrDefault();
                    if (mainWindow != null)
                    {
                        mainWindow.cachedDossi.RefreshDossierPath();

                    }
                    MessageBox.Show(
                        $"Chemin du dossier ajouté avec succès!",
                        "Ajout réussi",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error saving directory to file: {ex.Message}");
                MessageBox.Show(
                    $"Erreur lors de la sauvegarde du chemin du dossier : {ex.Message}",
                    "Erreur",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }
        }

        private void RootButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                using (var dialog = new System.Windows.Forms.FolderBrowserDialog())
                {
                    dialog.Description = "Sélectionnez le répertoire racine";
                    if (dialog.ShowDialog() != System.Windows.Forms.DialogResult.OK)
                        return;

                    string selectedPath = dialog.SelectedPath;
                    if (string.IsNullOrWhiteSpace(selectedPath))
                    {
                        MessageBox.Show("Aucun répertoire sélectionné.", "Erreur",
                            MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }

                    // Save the selected path to .txt file (replace if exists)
                    string pathFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, RootFolderPathFileName);
                    File.WriteAllText(pathFile, selectedPath);

                    // Create Affaires folder and subfolders
                    string affairesPath = Path.Combine(selectedPath, "Affaires");
                    Directory.CreateDirectory(affairesPath);

                    foreach (string subfolder in AffairesSubfolders)
                    {
                        string subPath = Path.Combine(affairesPath, subfolder);
                        Directory.CreateDirectory(subPath);
                    }

                    MessageBox.Show($"Répertoire racine enregistré et structure créée :\n{affairesPath}",
                        "Succès", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur : {ex.Message}", "Erreur",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void TemplateButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var details = ParseProjectDetails();
                if (!details.TryGetValue("Project Name", out string projectName) || string.IsNullOrWhiteSpace(projectName))
                {
                    MessageBox.Show("Veuillez sélectionner un projet dans les informations générales.",
                        "Projet requis", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
                if (!details.TryGetValue("ProjectType", out string projectType) || string.IsNullOrWhiteSpace(projectType))
                {
                    MessageBox.Show("Le type de projet est manquant. Veuillez le renseigner dans les informations générales.",
                        "Type de projet requis", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
                if (!details.TryGetValue("ClientName", out string clientName) || string.IsNullOrWhiteSpace(clientName))
                {
                    MessageBox.Show("Le client est manquant. Veuillez sélectionner un client et un projet.",
                        "Client requis", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Read root folder path from saved .txt file
                string pathFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, RootFolderPathFileName);
                if (!File.Exists(pathFile))
                {
                    MessageBox.Show("Veuillez d'abord sélectionner le répertoire racine avec le bouton \"Répertoire\" ci-dessus.",
                        "Répertoire racine requis", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
                string rootPath = File.ReadAllText(pathFile).Trim();
                if (string.IsNullOrWhiteSpace(rootPath) || !Directory.Exists(rootPath))
                {
                    MessageBox.Show("Le répertoire racine enregistré est invalide ou n'existe plus.",
                        "Erreur", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                // Affaires/{SelectedProjectType}/{ProjectName} — use existing type folder names (e.g. "Type V" not "V")
                string typeFolder = ResolveTypeFolderName(projectType);

                string projectTypePath = Path.Combine(rootPath, "Affaires", typeFolder);
                string projectFolderName = projectName.Trim();
                foreach (char c in Path.GetInvalidFileNameChars())
                    projectFolderName = projectFolderName.Replace(c, '\0');
                projectFolderName = projectFolderName.Replace("\0", "").Trim();
                if (string.IsNullOrEmpty(projectFolderName)) projectFolderName = "Projet";

                string projectFolderPath = Path.Combine(projectTypePath, projectFolderName);
                Directory.CreateDirectory(projectFolderPath);

                // COSSI, COSSI/{CurrentYear}-remplacement ECS, COSSI/{CurrentYear}-DHW replacement
                int year = DateTime.Now.Year;
                string cossiPath = Path.Combine(projectFolderPath, "COSSI");
                Directory.CreateDirectory(cossiPath);
                Directory.CreateDirectory(Path.Combine(cossiPath, $"{year}-remplacement ECS"));
                string dhwPath = Path.Combine(cossiPath, $"{year}-DHW replacement");
                Directory.CreateDirectory(dhwPath);

                // Subfolders inside {CurrentYear}-DHW replacement
                var dhwSubfolders = new[]
                {
                    "01-Avis CCDSA",
                    "02-Avis BCT",
                    "03-Documents Constructeur-installateur",
                    "04-Notice de sécurité incendie",
                    "05-CCF-Tableau de Correlation",
                    "06-Plans de Zoning",
                    "07-Dossier BE SSI AVIS",
                    "08-Avis sur documents entreprises",
                    "09-Compte Rendu chantier SSI",
                    "10-Documents sources D.SSI",
                    "11-Dossier DOE entreprise",
                    "12-PVRT SSI",
                    "13-Plan originaux architecte",
                    "14-Ensemble Doc administratif",
                    "15-Counier important à conserver",
                    "16-Attestation Remise de dossier d'identité"
                };
                foreach (string sub in dhwSubfolders)
                    Directory.CreateDirectory(Path.Combine(dhwPath, sub));
                // CCF and TC subfolders under 05-CCF-Tableau de Correlation
                string ccfTableFolder = Path.Combine(dhwPath, "05-CCF-Tableau de Correlation");
                Directory.CreateDirectory(Path.Combine(ccfTableFolder, "CCF"));
                Directory.CreateDirectory(Path.Combine(ccfTableFolder, "TC"));

                // Save full path of project folder to Projects.Affairs in database
                string affairsValue = Path.Combine(rootPath, "Affaires", typeFolder, projectFolderName);
                SaveAffairsToDatabase(clientName, projectName, affairsValue);

                MessageBox.Show($"Dossier projet créé et chemin enregistré :\n{affairsValue}",
                    "Succès", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur : {ex.Message}", "Erreur",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void SaveAffairsToDatabase(string clientName, string projectName, string affairsPath)
        {
            string dbPath = Information.SelectedDbPath;
            if (!File.Exists(dbPath))
            {
                MessageBox.Show("Base de données introuvable.", "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }
            try
            {
                using (var connection = new SQLiteConnection($"Data Source={dbPath};Version=3;"))
                {
                    connection.Open();
                    const string updateQuery = "UPDATE Projects SET Affairs = @Affairs WHERE ClientName = @ClientName AND ProjectName = @ProjectName";
                    using (var command = new SQLiteCommand(updateQuery, connection))
                    {
                        command.Parameters.AddWithValue("@Affairs", affairsPath);
                        command.Parameters.AddWithValue("@ClientName", clientName);
                        command.Parameters.AddWithValue("@ProjectName", projectName);
                        command.ExecuteNonQuery();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Impossible d'enregistrer le chemin dans la base : {ex.Message}",
                    "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }
}