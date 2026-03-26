using System;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;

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
    public partial class ERP : UserControl
    {
        public ERP()
        {
            InitializeComponent();
            this.Loaded += ERP_Loaded;
        }

        private void ERP_Loaded(object sender, RoutedEventArgs e)
        {
            EnableAllTextBoxes();
        }

        private void EnableAllTextBoxes()
        {
            // Enable all textboxes
            foreach (var child in FindVisualChildren<TextBox>(this))
            {
                child.IsEnabled = true;
            }
        }

        private void EnregistrerButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string filePath = Path.Combine(projectDirectory, "Settings.txt");

                // Get ERP text
                string erpText = ERPTextBox.Text.Trim();

                // Get all non-empty type textboxes
                var typeEntries = FindVisualChildren<TextBox>(this)
                    .Where(textBox => textBox.Name.StartsWith("Type") &&
                                     textBox.Name.EndsWith("TextBox") &&
                                     !string.IsNullOrWhiteSpace(textBox.Text))
                    .Select(textBox => new
                    {
                        TypeName = textBox.Name.Replace("TextBox", "").Replace("Type", ""),
                        Text = textBox.Text.Trim()
                    })
                    .ToList();

                // Write to file
                using (StreamWriter writer = new StreamWriter(filePath, false))
                {
                    writer.WriteLine("[ERP]");
                    writer.WriteLine($"ERPTEXT: {erpText}");

                    // Write all non-empty type entries
                    foreach (var entry in typeEntries)
                    {
                        writer.WriteLine($"{entry.TypeName}TEXT: {entry.Text}");
                    }
                }

                MessageBox.Show("Settings saved successfully!", "Success", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saving settings: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // Helper: recursive search for all textboxes
        private static System.Collections.Generic.IEnumerable<T> FindVisualChildren<T>(DependencyObject depObj) where T : DependencyObject
        {
            if (depObj != null)
            {
                for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(depObj); i++)
                {
                    DependencyObject child = System.Windows.Media.VisualTreeHelper.GetChild(depObj, i);
                    if (child is T t)
                        yield return t;

                    foreach (T childOfChild in FindVisualChildren<T>(child))
                        yield return childOfChild;
                }
            }
        }
    }
}