using System;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using MessageBox = System.Windows.MessageBox;
using UserControl = System.Windows.Controls.UserControl;

namespace French
{
    public partial class ERT : UserControl
    {
        private string settingsFile = "settings.txt"; // File in project directory

        public ERT()
        {
            InitializeComponent();
        }

        private void EnregistrerButton_Click(object sender, RoutedEventArgs e)
        {
            string ertText = ERTTextBox.Text.Trim();
            if (string.IsNullOrEmpty(ertText))
            {
                MessageBox.Show("Please enter some text in ERTTextBox before saving.");
                return;
            }

            // Ensure file exists
            if (!File.Exists(settingsFile))
            {
                File.WriteAllText(settingsFile, "");
            }

            var lines = File.ReadAllLines(settingsFile).ToList();

            int ertSectionIndex = lines.FindIndex(l => l.Trim() == "[ERT]");

            if (ertSectionIndex == -1)
            {
                // Append new section if not found
                lines.Add("[ERT]");
                lines.Add($"ERTTEXT: {ertText}");
            }
            else
            {
                // Section exists → check for ERTTEXT line
                int ertTextIndex = lines.FindIndex(ertSectionIndex + 1, l => l.StartsWith("ERTTEXT:"));
                if (ertTextIndex == -1)
                {
                    lines.Insert(ertSectionIndex + 1, $"ERTTEXT: {ertText}");
                }
                else
                {
                    lines[ertTextIndex] = $"ERTTEXT: {ertText}";
                }
            }

            File.WriteAllLines(settingsFile, lines);
            MessageBox.Show("ERT data saved successfully!");
        }
    }
}
