using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Printing;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using Microsoft.Win32;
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
using PrintDialog= System.Windows.Controls.PrintDialog;

namespace French
{
    public partial class DOSSI : UserControl
    {
        private string currentDossierPath;
        private Dictionary<string, string> folderMappings;

        public DOSSI()
        {
            InitializeComponent();
            InitializeFolderMappings();
            LoadDossierPath();
        }

        private void InitializeFolderMappings()
        {
            folderMappings = new Dictionary<string, string>
            {
                {"A1", "A1 - Présentation du SSI"},
                {"B2", "B2 - Listes des matériels du SSI installé"},
                {"C3", "C3 - Consignes pour l'exploitation du SSI"},
                {"D4", "D4 - Plans des Zones de Détection (ZD)"},
                {"E5", "E5 - Plans des Zones de mise en sécurité (ZS)"},
                {"F6", "F6 - Plans de recolement détection"},
                {"G7", "G7 - Plans de recolement SMSI"},
                {"H8", "H8 - Plans du SSS"},
                {"I9", "I9 - Corrélation entre ZD et ZS telles que réalisées"},
                {"J10", "J10 - Corrélation entre ZS et DCT telles que réalisées"},
                {"K11", "K11 - Schémas unifilaires du SSI installés"},
                {"L12", "L12 - Listing de programmation ECS"},
                {"M13", "M13 - Listing de programmation CMSI"},
                {"N14", "N14 - Plans d'implantation SSI"},
                {"O15", "O15 - Notice technique SSI"},
                {"P16", "P16 - Procès-verbal de réception SSI"},
                {"Q17", "Q17 - Rapport d'essais SSI"},
                {"R18", "R18 - Rapport de vérification SSI"},
                {"S19", "S19 - Fiche d'entretien SSI"},
                {"T20", "T20 - Plan de maintenance SSI"},
                {"U21", "U21 - Notices d'exploitation et maintenance"},
                {"V22", "V22 - Justificatif de conformité des équipements"},
                {"W23", "W23 - Justificatifs d'associativité des équipements"},
                {"X24", "X24 - Rapport d'essais par autocontrole"}
            };
        }

        private void LoadDossierPath()
        {
            try
            {
                string directoryFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Directory.txt");
                if (File.Exists(directoryFile))
                {
                    // Read all lines from Directory.txt
                    string[] allDirectoryPaths = File.ReadAllLines(directoryFile)
                        .Where(line => !string.IsNullOrWhiteSpace(line))
                        .Select(line => line.Trim())
                        .ToArray();

                    if (allDirectoryPaths.Length == 0)
                    {
                        currentDossierPath = null;
                        MessageBox.Show("Aucun dossier SSI trouvé dans le fichier Directory.txt.",
                                      "Dossier non trouvé",
                                      MessageBoxButton.OK,
                                      MessageBoxImage.Warning);
                        return;
                    }

                    // Parse project details to get client name, project name, and project type
                    var projectDetails = ParseProjectDetails();

                    string clientName = projectDetails.ContainsKey("ClientName") ? projectDetails["ClientName"] : "";
                    string projectName = projectDetails.ContainsKey("Project Name") ? projectDetails["Project Name"] : "";
                    string projectType = projectDetails.ContainsKey("ProjectType") ? projectDetails["ProjectType"] : "";

                    // Validate that we have the required information
                    if (string.IsNullOrWhiteSpace(clientName) || string.IsNullOrWhiteSpace(projectName) || string.IsNullOrWhiteSpace(projectType))
                    {
                        // If project details are missing, use the first directory as fallback
                        currentDossierPath = allDirectoryPaths.First();
                        Debug.WriteLine($"Project details incomplete. Using first directory: {currentDossierPath}");
                    }
                    else
                    {
                        // Search for matching directory
                        currentDossierPath = FindMatchingDirectory(allDirectoryPaths, clientName, projectName, projectType);

                        if (string.IsNullOrEmpty(currentDossierPath))
                        {
                            // No matching directory found, use the first one as fallback
                            currentDossierPath = allDirectoryPaths.First();
                            Debug.WriteLine($"No matching directory found. Using first directory: {currentDossierPath}");
                        }
                        else
                        {
                            Debug.WriteLine($"Found matching directory: {currentDossierPath}");
                        }
                    }

                    // Validate that the selected directory exists
                    if (!Directory.Exists(currentDossierPath))
                    {
                        MessageBox.Show($"Le dossier spécifié n'existe pas: {currentDossierPath}",
                                      "Dossier introuvable",
                                      MessageBoxButton.OK,
                                      MessageBoxImage.Warning);
                        currentDossierPath = null;
                    }
                    else
                    {
                        Debug.WriteLine($"Successfully loaded dossier path: {currentDossierPath}");
                    }
                }
                else
                {
                    currentDossierPath = null;
                    MessageBox.Show("Aucun dossier SSI trouvé. Veuillez d'abord créer un dossier via les paramètres.",
                                  "Dossier non trouvé",
                                  MessageBoxButton.OK,
                                  MessageBoxImage.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur lors du chargement du dossier: {ex.Message}",
                              "Erreur",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
                currentDossierPath = null;
            }
        }

        private string FindMatchingDirectory(string[] directoryPaths, string clientName, string projectName, string projectType)
        {
            // Clean the names for comparison - but keep spaces for folder names
            string cleanClientName = CleanFileName(clientName);
            string cleanProjectName = CleanFileName(projectName);

            // Expected folder patterns - use the cleaned names with spaces
            string expectedTypeFolder = $"Type {projectType}";
            string expectedClientProjectFolder = $"{cleanClientName}-{cleanProjectName}";
            string expectedFullPath = Path.Combine(expectedTypeFolder, expectedClientProjectFolder, "DOSSI");

            Debug.WriteLine($"Searching for: {expectedFullPath}");
            Debug.WriteLine($"Client: '{cleanClientName}', Project: '{cleanProjectName}', Type: '{projectType}'");

            foreach (string directoryPath in directoryPaths)
            {
                try
                {
                    Debug.WriteLine($"Checking directory: {directoryPath}");

                    // Normalize both paths for comparison
                    string normalizedPath = Path.GetFullPath(directoryPath).TrimEnd(Path.DirectorySeparatorChar);
                    string normalizedExpectedPath = Path.GetFullPath(expectedFullPath).TrimEnd(Path.DirectorySeparatorChar);

                    // Method 1: Check if the path ends with the expected structure
                    if (normalizedPath.EndsWith(normalizedExpectedPath, StringComparison.OrdinalIgnoreCase))
                    {
                        Debug.WriteLine($"Found exact match: {directoryPath}");
                        return directoryPath;
                    }

                    // Method 2: Check individual components
                    string[] pathParts = normalizedPath.Split(Path.DirectorySeparatorChar);
                    string[] expectedParts = normalizedExpectedPath.Split(Path.DirectorySeparatorChar);

                    if (pathParts.Length >= 3)
                    {
                        bool hasTypeFolder = pathParts[pathParts.Length - 3].Equals(expectedTypeFolder, StringComparison.OrdinalIgnoreCase);
                        bool hasClientProjectFolder = pathParts[pathParts.Length - 2].Equals(expectedClientProjectFolder, StringComparison.OrdinalIgnoreCase);
                        bool endsWithDossier = pathParts[pathParts.Length - 1].Equals("DOSSI", StringComparison.OrdinalIgnoreCase);

                        if (hasTypeFolder && hasClientProjectFolder && endsWithDossier)
                        {
                            Debug.WriteLine($"Found match by components: {directoryPath}");
                            return directoryPath;
                        }
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"Error processing directory path '{directoryPath}': {ex.Message}");
                    // Continue with next path
                }
            }

            Debug.WriteLine("No matching directory found after checking all paths");

            // Return the first directory as fallback
            return directoryPaths.FirstOrDefault();
        }
        public void RefreshDossierPath()
        {
            try
            {
                Debug.WriteLine("Refreshing dossier path...");

                // Clear the current path first
                currentDossierPath = null;

                // Reload the dossier path with updated project details
                LoadDossierPath();

                // Optional: Show confirmation message
                if (!string.IsNullOrEmpty(currentDossierPath))
                {
                    Debug.WriteLine($"Successfully refreshed dossier path to: {currentDossierPath}");
                }
                else
                {
                    Debug.WriteLine("No valid dossier path found after refresh");
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error refreshing dossier path: {ex.Message}");
                MessageBox.Show($"Erreur lors de l'actualisation du dossier: {ex.Message}",
                              "Erreur",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
            }
        }

        private string CleanFileName(string fileName)
        {
            if (string.IsNullOrEmpty(fileName))
                return "";

            // Remove ONLY invalid file system characters, keep spaces
            char[] invalidChars = Path.GetInvalidFileNameChars();

            // Replace invalid characters with empty string but keep spaces
            string clean = new string(fileName.Where(c => !invalidChars.Contains(c)).ToArray());

            // Trim and replace multiple spaces with single space
            clean = System.Text.RegularExpressions.Regex.Replace(clean.Trim(), @"\s+", " ");

            Debug.WriteLine($"Cleaned filename: '{fileName}' -> '{clean}'");
            return clean;
        }

        private Dictionary<string, string> ParseProjectDetails()
        {
            var details = new Dictionary<string, string>();
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string detailsDirectory = Path.Combine(projectDirectory, "ProjectDetails");

                // Check if directory exists
                if (!Directory.Exists(detailsDirectory))
                {
                    Debug.WriteLine("ProjectDetails directory does not exist");
                    return details;
                }

                // Find the most recent Project_details.txt file
                var projectFiles = Directory.GetFiles(detailsDirectory, "Project_details.txt")
                                          .OrderByDescending(f => new FileInfo(f).LastWriteTime)
                                          .ToList();

                if (projectFiles.Any())
                {
                    string latestFile = projectFiles.First();
                    Debug.WriteLine($"Reading project details from: {latestFile}");

                    foreach (var line in File.ReadAllLines(latestFile))
                    {
                        var parts = line.Split(new[] { ':' }, 2);
                        if (parts.Length == 2)
                        {
                            string key = parts[0].Trim();
                            string value = parts[1].Trim();
                            details[key] = value;

                            Debug.WriteLine($"Found detail: {key} = {value}");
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

        private void DocumentButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button == null) return;

            var grid = button.Parent as Grid;
            if (grid == null) return;

            string code = FindCodeFromGrid(grid);

            if (string.IsNullOrEmpty(code))
            {
                MessageBox.Show("Impossible d'identifier le code du dossier.",
                              "Erreur",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
                return;
            }

            if (folderMappings.TryGetValue(code, out string folderName))
            {
                OpenFolder(folderName);
            }
            else
            {
                MessageBox.Show($"Aucun mapping trouvé pour le code: {code}",
                              "Erreur",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
            }
        }

        private void PrintButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button == null) return;

            var grid = button.Parent as Grid;
            if (grid == null) return;

            // Find the ComboBox in the same grid (Column 1)
            ComboBox statusComboBox = FindComboBoxInGrid(grid);

            if (statusComboBox == null)
            {
                MessageBox.Show("Impossible de trouver le sélecteur de statut.",
                              "Erreur",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
                return;
            }

            // Get the selected status
            string selectedStatus = GetSelectedStatus(statusComboBox);

            // Check if status requires configuration message
            if (selectedStatus == "Non transmis" || selectedStatus == "Sans objet")
            {
                MessageBox.Show("First configure the word file in the settings tab",
                              "Configuration Required",
                              MessageBoxButton.OK,
                              MessageBoxImage.Information);
                return;
            }

            // Only proceed for "Transmis" and "En attente"
            string code = FindCodeFromGrid(grid);

            if (string.IsNullOrEmpty(code))
            {
                MessageBox.Show("Impossible d'identifier le code du dossier.",
                              "Erreur",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
                return;
            }

            if (folderMappings.TryGetValue(code, out string folderName))
            {
                ShowPrintDialog(folderName);
            }
            else
            {
                MessageBox.Show($"Aucun mapping trouvé pour le code: {code}",
                              "Erreur",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
            }
        }

        private ComboBox FindComboBoxInGrid(Grid grid)
        {
            foreach (var child in grid.Children)
            {
                if (child is ComboBox comboBox && Grid.GetColumn(comboBox) == 1)
                {
                    return comboBox;
                }
            }
            return null;
        }

        private string GetSelectedStatus(ComboBox comboBox)
        {
            if (comboBox.SelectedItem is ComboBoxItem selectedItem)
            {
                return selectedItem.Content?.ToString() ?? string.Empty;
            }
            return string.Empty;
        }

        private void ShowPrintDialog(string folderName)
        {
            if (string.IsNullOrEmpty(currentDossierPath))
            {
                MessageBox.Show("Aucun dossier SSI n'est sélectionné.",
                              "Dossier non trouvé",
                              MessageBoxButton.OK,
                              MessageBoxImage.Warning);
                return;
            }

            try
            {
                string folderPath = Path.Combine(currentDossierPath, folderName);

                if (!Directory.Exists(folderPath))
                {
                    MessageBox.Show($"Le dossier '{folderName}' n'existe pas.",
                                  "Dossier introuvable",
                                  MessageBoxButton.OK,
                                  MessageBoxImage.Warning);
                    return;
                }

                // Get all files from the folder
                var files = Directory.GetFiles(folderPath)
                    .Where(f => IsPrintableFile(f))
                    .ToArray();

                if (files.Length == 0)
                {
                    MessageBox.Show($"Aucun document imprimable trouvé dans le dossier '{folderName}'.",
                                  "Aucun document",
                                  MessageBoxButton.OK,
                                  MessageBoxImage.Information);
                    return;
                }

                // Show file selection dialog
                var printDialog = new PrintFileSelectionDialog(files, folderName);
                if (printDialog.ShowDialog() == true)
                {
                    var selectedFiles = printDialog.SelectedFiles;
                    if (selectedFiles.Any())
                    {
                        // Check if printer is available
                        if (!IsPrinterAvailable())
                        {
                            var result = MessageBox.Show(
                                "Aucune imprimante n'est détectée. Voulez-vous ouvrir les documents sélectionnés pour les imprimer manuellement?",
                                "Aucune imprimante détectée",
                                MessageBoxButton.YesNo,
                                MessageBoxImage.Question);

                            if (result == MessageBoxResult.Yes)
                            {
                                OpenFilesForManualPrinting(selectedFiles);
                                return;
                            }
                            else
                            {
                                return;
                            }
                        }

                        PrintFiles(selectedFiles);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur lors de la sélection des documents: {ex.Message}",
                              "Erreur",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
            }
        }

        private bool IsPrinterAvailable()
        {
            try
            {
                // Method 1: Try to get the default printer
                var printDialog = new PrintDialog();
                return printDialog.PrintQueue != null;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error checking default printer: {ex.Message}");

                try
                {
                    // Method 2: Check if any printers are installed
                    using (var printServer = new LocalPrintServer())
                    {
                        var queues = printServer.GetPrintQueues(new[] { EnumeratedPrintQueueTypes.Local, EnumeratedPrintQueueTypes.Connections });
                        return queues.Any();
                    }
                }
                catch (Exception ex2)
                {
                    Debug.WriteLine($"Error checking all printers: {ex2.Message}");
                    return false;
                }
            }
        }

        private void OpenFilesForManualPrinting(List<string> filePaths)
        {
            try
            {
                foreach (string filePath in filePaths)
                {
                    OpenFileForPrinting(filePath);
                }

                MessageBox.Show($"{filePaths.Count} document(s) ouvert(s). Vous pouvez maintenant les imprimer manuellement.",
                              "Documents ouverts",
                              MessageBoxButton.OK,
                              MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur lors de l'ouverture des documents: {ex.Message}",
                              "Erreur",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
            }
        }

        private void OpenFileForPrinting(string filePath)
        {
            try
            {
                Process process = new Process();
                process.StartInfo.FileName = filePath;
                process.StartInfo.UseShellExecute = true;
                process.StartInfo.Verb = "open"; // Open instead of print
                process.Start();
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error opening file {filePath}: {ex.Message}");
                throw new Exception($"Impossible d'ouvrir le fichier: {Path.GetFileName(filePath)}");
            }
        }

        private bool IsPrintableFile(string filePath)
        {
            string extension = Path.GetExtension(filePath).ToLower();
            return extension == ".pdf" || extension == ".doc" || extension == ".docx" ||
                   extension == ".txt" || extension == ".xls" || extension == ".xlsx" ||
                   extension == ".jpg" || extension == ".jpeg" || extension == ".png" ||
                   extension == ".bmp";
        }

        private void PrintFiles(List<string> filePaths)
        {
            int successCount = 0;
            int failCount = 0;
            List<string> failedFiles = new List<string>();

            foreach (string filePath in filePaths)
            {
                try
                {
                    PrintFile(filePath);
                    successCount++;
                    // Small delay between prints to avoid overwhelming the system
                    System.Threading.Thread.Sleep(1000);
                }
                catch (Exception ex)
                {
                    failCount++;
                    failedFiles.Add($"{Path.GetFileName(filePath)}: {ex.Message}");
                    Debug.WriteLine($"Failed to print {filePath}: {ex.Message}");
                }
            }

            // Show comprehensive result message
            string message;
            if (successCount > 0 && failCount == 0)
            {
                message = $"{successCount} document(s) envoyé(s) à l'imprimante avec succès.";
            }
            else if (successCount > 0 && failCount > 0)
            {
                message = $"{successCount} document(s) imprimé(s) avec succès.\n\n" +
                         $"{failCount} document(s) en échec:\n" +
                         string.Join("\n", failedFiles);
            }
            else
            {
                message = "Aucun document n'a pu être imprimé.\n\n" +
                         "Échecs:\n" +
                         string.Join("\n", failedFiles);
            }

            MessageBox.Show(message,
                          "Résultat de l'impression",
                          MessageBoxButton.OK,
                          failCount > 0 ? MessageBoxImage.Warning : MessageBoxImage.Information);
        }

        private void PrintFile(string filePath)
        {
            try
            {
                string extension = Path.GetExtension(filePath).ToLower();

                switch (extension)
                {
                    case ".pdf":
                        PrintPdfFile(filePath);
                        break;
                    case ".doc":
                    case ".docx":
                        PrintWordFile(filePath);
                        break;
                    case ".txt":
                        PrintTextFile(filePath);
                        break;
                    case ".jpg":
                    case ".jpeg":
                    case ".png":
                    case ".bmp":
                        PrintImageFile(filePath);
                        break;
                    default:
                        // Try to print using default application
                        PrintUsingDefaultApplication(filePath);
                        break;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error printing file {filePath}: {ex.Message}");

                // If printing fails, offer to open the file for manual printing
                var result = MessageBox.Show(
                    $"Impossible d'imprimer '{Path.GetFileName(filePath)}'. Voulez-vous l'ouvrir pour l'imprimer manuellement?",
                    "Échec de l'impression",
                    MessageBoxButton.YesNo,
                    MessageBoxImage.Question);

                if (result == MessageBoxResult.Yes)
                {
                    OpenFileForPrinting(filePath);
                }
                else
                {
                    throw new Exception($"Échec de l'impression: {ex.Message}");
                }
            }
        }

        private void PrintPdfFile(string filePath)
        {
            // Method 1: Using Adobe Reader if available
            try
            {
                string adobePath = @"C:\Program Files\Adobe\Acrobat DC\Acrobat\Acrobat.exe";
                if (File.Exists(adobePath))
                {
                    Process.Start(adobePath, $"/p /h {filePath}");
                    return;
                }
            }
            catch { }

            // Method 2: Using default PDF handler
            PrintUsingDefaultApplication(filePath);
        }

        private void PrintWordFile(string filePath)
        {
            try
            {
                // Method 1: Try using Microsoft Word if installed
                if (TryPrintWithWord(filePath))
                    return;

                // Method 2: Try default application
                if (TryPrintWithDefaultApplication(filePath))
                    return;

                // Method 3: If all printing methods fail, offer to open for manual printing
                throw new Exception("Aucune méthode d'impression automatique disponible");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error printing Word file {filePath}: {ex.Message}");
                throw;
            }
        }

        private bool TryPrintWithWord(string filePath)
        {
            try
            {
                // Check if Word is installed
                string[] possiblePaths = {
                    @"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE",
                    @"C:\Program Files\Microsoft Office\Office16\WINWORD.EXE",
                    @"C:\Program Files\Microsoft Office\root\Office15\WINWORD.EXE",
                    @"C:\Program Files\Microsoft Office\Office15\WINWORD.EXE",
                    @"C:\Program Files\Microsoft Office\root\Office14\WINWORD.EXE",
                    @"C:\Program Files\Microsoft Office\Office14\WINWORD.EXE"
                };

                string wordPath = possiblePaths.FirstOrDefault(File.Exists);

                if (wordPath != null)
                {
                    Process process = new Process();
                    process.StartInfo.FileName = wordPath;
                    process.StartInfo.Arguments = $"/q /n /mFilePrintDefault /mFileExit \"{filePath}\"";
                    process.StartInfo.CreateNoWindow = true;
                    process.StartInfo.WindowStyle = ProcessWindowStyle.Hidden;
                    process.StartInfo.UseShellExecute = false;
                    process.Start();

                    // Wait for Word to process the print command
                    if (process.WaitForExit(30000)) // Wait up to 30 seconds
                    {
                        return process.ExitCode == 0;
                    }
                    else
                    {
                        process.Kill();
                        return false;
                    }
                }
            }
            catch
            {
                // Ignore errors and try next method
            }
            return false;
        }

        private bool TryPrintWithDefaultApplication(string filePath)
        {
            try
            {
                Process process = new Process();
                process.StartInfo.FileName = filePath;
                process.StartInfo.Verb = "print";
                process.StartInfo.CreateNoWindow = true;
                process.StartInfo.WindowStyle = ProcessWindowStyle.Hidden;
                process.StartInfo.UseShellExecute = true;
                process.Start();

                // Wait a reasonable time for the print spooler
                System.Threading.Thread.Sleep(5000);
                return true;
            }
            catch
            {
                return false;
            }
        }

        private void PrintTextFile(string filePath)
        {
            try
            {
                string content = File.ReadAllText(filePath);

                PrintDialog printDialog = new PrintDialog();
                if (printDialog.ShowDialog() == true)
                {
                    FlowDocument document = new FlowDocument();
                    document.Blocks.Add(new Paragraph(new Run(content)));

                    document.PageHeight = printDialog.PrintableAreaHeight;
                    document.PageWidth = printDialog.PrintableAreaWidth;
                    document.PagePadding = new Thickness(50);
                    document.ColumnGap = 0;
                    document.ColumnWidth = printDialog.PrintableAreaWidth;

                    IDocumentPaginatorSource idpSource = document;
                    printDialog.PrintDocument(idpSource.DocumentPaginator, $"Printing: {Path.GetFileName(filePath)}");
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error printing text file: {ex.Message}");
                PrintUsingDefaultApplication(filePath);
            }
        }

        private void PrintImageFile(string filePath)
        {
            PrintUsingDefaultApplication(filePath);
        }

        private void PrintUsingDefaultApplication(string filePath)
        {
            try
            {
                Process process = new Process();
                process.StartInfo.FileName = filePath;
                process.StartInfo.Verb = "print";
                process.StartInfo.CreateNoWindow = true;
                process.StartInfo.WindowStyle = ProcessWindowStyle.Hidden;
                process.StartInfo.UseShellExecute = true;
                process.Start();

                // Wait for the process to complete printing
                process.WaitForExit(10000); // Wait up to 10 seconds

                if (!process.HasExited)
                {
                    process.Kill();
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error printing with default application: {ex.Message}");
                throw new Exception($"Impossible d'imprimer avec l'application par défaut: {ex.Message}");
            }
        }

        private string FindCodeFromGrid(Grid grid)
        {
            foreach (var child in grid.Children)
            {
                if (child is StackPanel stackPanel && Grid.GetColumn(stackPanel) == 0)
                {
                    foreach (var stackChild in stackPanel.Children)
                    {
                        if (stackChild is TextBlock codeTextBlock && codeTextBlock.Text.Contains("-"))
                        {
                            string fullText = codeTextBlock.Text.Trim();
                            int dashIndex = fullText.IndexOf('-');
                            if (dashIndex > 0)
                            {
                                return fullText.Substring(0, dashIndex).Trim();
                            }
                            return fullText.Replace("-", "").Trim();
                        }
                    }
                }
            }
            return null;
        }

        private void OpenFolder(string folderName)
        {
            if (string.IsNullOrEmpty(currentDossierPath))
            {
                MessageBox.Show("Aucun dossier SSI n'est sélectionné.",
                              "Dossier non trouvé",
                              MessageBoxButton.OK,
                              MessageBoxImage.Warning);
                return;
            }

            try
            {
                string folderPath = Path.Combine(currentDossierPath, folderName);

                if (!Directory.Exists(folderPath))
                {
                    Directory.CreateDirectory(folderPath);
                    MessageBox.Show($"Le dossier '{folderName}' n'existait pas et a été créé.",
                                  "Dossier créé",
                                  MessageBoxButton.OK,
                                  MessageBoxImage.Information);
                }

                Process.Start("explorer.exe", folderPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Impossible d'ouvrir le dossier '{folderName}': {ex.Message}",
                              "Erreur",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
            }
        }

        private void OpenMainDossierButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrEmpty(currentDossierPath))
            {
                MessageBox.Show("Aucun dossier SSI n'est sélectionné.",
                              "Dossier inaccessible",
                              MessageBoxButton.OK,
                              MessageBoxImage.Warning);
                return;
            }

            try
            {
                if (Directory.Exists(currentDossierPath))
                {
                    Process.Start("explorer.exe", currentDossierPath);
                }
                else
                {
                    MessageBox.Show("Le dossier principal n'existe pas.",
                                  "Dossier introuvable",
                                  MessageBoxButton.OK,
                                  MessageBoxImage.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Impossible d'ouvrir le dossier principal: {ex.Message}",
                              "Erreur",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
            }
        }
    }

    // Custom dialog for file selection (unchanged)
    public class PrintFileSelectionDialog
    {
        private string[] files;
        private string folderName;
        private List<string> selectedFiles = new List<string>();

        public PrintFileSelectionDialog(string[] files, string folderName)
        {
            this.files = files;
            this.folderName = folderName;
        }

        public List<string> SelectedFiles => selectedFiles;

        public bool ShowDialog()
        {
            var window = new Window
            {
                Title = $"Sélectionner les documents à imprimer - {folderName}",
                Width = 600,
                Height = 400,
                WindowStartupLocation = WindowStartupLocation.CenterScreen,
                ResizeMode = ResizeMode.NoResize
            };

            var stackPanel = new StackPanel();

            // Title
            var titleText = new TextBlock
            {
                Text = $"Sélectionnez les documents à imprimer depuis: {folderName}",
                FontWeight = FontWeights.Bold,
                FontSize = 14,
                Margin = new Thickness(10),
                TextWrapping = TextWrapping.Wrap
            };
            stackPanel.Children.Add(titleText);

            // File list
            var listBox = new System.Windows.Controls.ListBox
            {
                Margin = new Thickness(10),
                Height = 250,
                SelectionMode = System.Windows.Controls.SelectionMode.Extended
            };

            foreach (var file in files)
            {
                var fileName = Path.GetFileName(file);
                listBox.Items.Add(fileName);
            }

            stackPanel.Children.Add(listBox);

            // Buttons
            var buttonPanel = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                Margin = new Thickness(10)
            };

            var selectAllButton = new Button
            {
                Content = "Tout sélectionner",
                Margin = new Thickness(5),
                Padding = new Thickness(10, 5, 10, 5)
            };

            var printButton = new Button
            {
                Content = "Imprimer la sélection",
                Margin = new Thickness(5),
                Padding = new Thickness(10, 5, 10, 5),
                Background = Brushes.LightBlue
            };

            var cancelButton = new Button
            {
                Content = "Annuler",
                Margin = new Thickness(5),
                Padding = new Thickness(10, 5, 10, 5)
            };

            selectAllButton.Click += (s, e) => listBox.SelectAll();
            printButton.Click += (s, e) =>
            {
                selectedFiles.Clear();
                foreach (var selectedItem in listBox.SelectedItems)
                {
                    string fileName = selectedItem.ToString();
                    string fullPath = files.First(f => Path.GetFileName(f) == fileName);
                    selectedFiles.Add(fullPath);
                }
                window.DialogResult = true;
                window.Close();
            };

            cancelButton.Click += (s, e) =>
            {
                window.DialogResult = false;
                window.Close();
            };

            buttonPanel.Children.Add(selectAllButton);
            buttonPanel.Children.Add(printButton);
            buttonPanel.Children.Add(cancelButton);

            stackPanel.Children.Add(buttonPanel);
            window.Content = stackPanel;

            return window.ShowDialog() == true;
        }
    }
}