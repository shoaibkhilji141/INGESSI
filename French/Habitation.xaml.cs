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
    public partial class Habitation : UserControl
    {
        private string settingsFile = "settings.txt"; // same shared file

        public Habitation()
        {
            InitializeComponent();
        }

        private void EnregistrerButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Collect values
                var textBoxData = new Dictionary<string, string>
                {
                    { "HABITEXT", HabitationTextBox.Text.Trim() },
                    { "FAMILLE1TEXT", Famille1TextBox.Text.Trim() },
                    { "FAMILLE2TEXT", Famille2TextBox.Text.Trim() },
                    { "FAMILLE3ATEXT", Famille3aTextBox.Text.Trim() },
                    { "FAMILLE3BTEXT", Famille3bTextBox.Text.Trim() },
                    { "FAMILLE4BTEXT", Famille4bTextBox.Text.Trim() }
                };

                if (!File.Exists(settingsFile))
                {
                    File.WriteAllText(settingsFile, "");
                }

                var lines = File.ReadAllLines(settingsFile).ToList();
                int habitationIndex = lines.FindIndex(l => l.Trim() == "[Habitation]");

                if (habitationIndex == -1)
                {
                    // Append new section if not found
                    lines.Add("[Habitation]");
                    foreach (var kvp in textBoxData)
                    {
                        if (!string.IsNullOrEmpty(kvp.Value))
                            lines.Add($"{kvp.Key}: {kvp.Value}");
                    }
                }
                else
                {
                    // Section exists → clear old values
                    int nextSectionIndex = lines.FindIndex(habitationIndex + 1, l => l.StartsWith("["));
                    if (nextSectionIndex == -1) nextSectionIndex = lines.Count;

                    lines.RemoveRange(habitationIndex + 1, nextSectionIndex - habitationIndex - 1);

                    // Insert new data
                    int insertIndex = habitationIndex + 1;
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
                MessageBox.Show("Habitation data saved successfully!");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saving Habitation data: {ex.Message}");
            }
        }
    }
}
