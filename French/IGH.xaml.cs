using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using MessageBox = System.Windows.MessageBox;
using UserControl = System.Windows.Controls.UserControl;

namespace French
{
    public partial class IGH : UserControl
    {
        private string settingsFile = "settings.txt"; // Same file as ERP/ERT

        public IGH()
        {
            InitializeComponent();
        }

        private void EnregistrerButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Collect data from all textboxes
                var textBoxData = new Dictionary<string, string>
                {
                    { "IGHTEXT", IGHTextBox.Text.Trim() },
                    { "GHATEXT", GHATextBox.Text.Trim() },
                    { "GHOTEXT", GHOTextBox.Text.Trim() },
                    { "GHRTEXT", GHRTextBox.Text.Trim() },
                    { "GHSTEXT", GHSTextBox.Text.Trim() },
                    { "GHTCTEXT", GHTCTextBox.Text.Trim() },
                    { "GHUTEXT", GHUTextBox.Text.Trim() },
                    { "GHW1TEXT", GHW1TextBox.Text.Trim() },
                    { "GHW2TEXT", GHW2TextBox.Text.Trim() },
                    { "GHZTEXT", GHZTextBox.Text.Trim() },
                    { "ITGHTEXT", ITGHTextBox.Text.Trim() }
                };

                if (!File.Exists(settingsFile))
                {
                    File.WriteAllText(settingsFile, "");
                }

                var lines = File.ReadAllLines(settingsFile).ToList();
                int ighSectionIndex = lines.FindIndex(l => l.Trim() == "[IGH]");

                if (ighSectionIndex == -1)
                {
                    // Append new section if not found
                    lines.Add("[IGH]");
                    foreach (var kvp in textBoxData)
                    {
                        if (!string.IsNullOrEmpty(kvp.Value))
                            lines.Add($"{kvp.Key}: {kvp.Value}");
                    }
                }
                else
                {
                    // Section exists → remove old section content first
                    int nextSectionIndex = lines.FindIndex(ighSectionIndex + 1, l => l.StartsWith("["));
                    if (nextSectionIndex == -1) nextSectionIndex = lines.Count;

                    lines.RemoveRange(ighSectionIndex + 1, nextSectionIndex - ighSectionIndex - 1);

                    // Insert new textbox data
                    int insertIndex = ighSectionIndex + 1;
                    foreach (var kvp in textBoxData)
                    {
                        if (!string.IsNullOrEmpty(kvp.Value))
                        {
                            lines.Insert(insertIndex, $"{kvp.Key}: {kvp.Value}");
                            insertIndex++;
                        }
                    }
                }

                File.WriteAllLines(settingsFile, lines);
                MessageBox.Show("IGH data saved successfully!");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saving IGH data: {ex.Message}");
            }
        }
    }
}
