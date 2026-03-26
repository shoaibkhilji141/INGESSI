using System;
using System.IO;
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
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Vml;
using MessageBox = System.Windows.MessageBox;
using UserControl = System.Windows.Controls.UserControl;

namespace French
{
    /// <summary>
    /// Interaction logic for CategoryB.xaml
    /// </summary>
    public partial class CategoryB : UserControl
    {
        public CategoryB()
        {
            InitializeComponent();
        }

        private void Button_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                string filePath = "CATEGORY.txt";

                // Build new section content
                List<string> newSection = new List<string>
                {
                    "[CategoryB]",
            $"CategoryBText: {BTextBox.Text}",
            $"CategoryBType1Text: {Type1.Text}",
            $"CategoryBType2Text: "
        };

                List<string> fileLines = new List<string>();

                if (File.Exists(filePath))
                    fileLines = File.ReadAllLines(filePath).ToList();

                // Find if [CategoryE] section already exists
                int startIndex = fileLines.FindIndex(line => line.Trim() == "[CategoryB]");

                if (startIndex != -1)
                {
                    // Section exists → replace until next section or EOF
                    int endIndex = startIndex + 1;
                    while (endIndex < fileLines.Count && !fileLines[endIndex].StartsWith("["))
                        endIndex++;

                    // Remove old lines
                    fileLines.RemoveRange(startIndex, endIndex - startIndex);

                    // Insert new lines
                    fileLines.InsertRange(startIndex, newSection);
                }
                else
                {
                    // Section not found → append at the end (with spacing if needed)
                    if (fileLines.Count > 0 && !string.IsNullOrWhiteSpace(fileLines.Last()))
                        fileLines.Add(""); // add a blank line before new section

                    fileLines.AddRange(newSection);
                }

                // Save back
                File.WriteAllLines(filePath, fileLines);

                MessageBox.Show("Données mises à jour dans CATEGORY.txt",
                                "Succès", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Erreur lors de l'enregistrement : " + ex.Message,
                                "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }
}
