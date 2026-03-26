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
    /// <summary>
    /// Interaction logic for ICPE.xaml
    /// </summary>
    public partial class ICPE : UserControl
    {
        private string settingsFile = "settings.txt"; // shared settings file

        public ICPE()
        {
            InitializeComponent();
        }

        private void EnregistrerButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                string icpeText = ICPETextBox.Text.Trim();

                if (!File.Exists(settingsFile))
                {
                    File.WriteAllText(settingsFile, "");
                }

                var lines = File.ReadAllLines(settingsFile).ToList();

                // Look for ICPE section
                int icpeIndex = lines.FindIndex(l => l.Trim() == "[ICPE]");

                if (icpeIndex == -1)
                {
                    // Append new section at end
                    lines.Add("[ICPE]");
                    if (!string.IsNullOrEmpty(icpeText))
                        lines.Add($"ICPETEXT: {icpeText}");
                }
                else
                {
                    // Section exists → clear old values
                    int nextSectionIndex = lines.FindIndex(icpeIndex + 1, l => l.StartsWith("["));
                    if (nextSectionIndex == -1) nextSectionIndex = lines.Count;

                    lines.RemoveRange(icpeIndex + 1, nextSectionIndex - icpeIndex - 1);

                    // Insert new data
                    if (!string.IsNullOrEmpty(icpeText))
                        lines.Insert(icpeIndex + 1, $"ICPETEXT: {icpeText}");
                }

                File.WriteAllLines(settingsFile, lines);
                MessageBox.Show("ICPE data saved successfully!");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saving ICPE data: {ex.Message}");
            }
        }
    }
}
