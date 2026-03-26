using System;
using System.Data.SQLite;
using System.IO;
using System.Linq;

namespace French
{
    /// <summary>
    /// Helper to get the current project's Affairs folder path from the database.
    /// Used by CCF, TC, and PVRT for document save/open paths.
    /// </summary>
    public static class ProjectPathHelper
    {
        private const string ConnectionString = "Data Source={0};Version=3;";

        /// <summary>
        /// Gets the project Affairs path from the database for the current project (from ProjectDetails file).
        /// Returns null if no path is stored or project details are missing.
        /// </summary>
        public static string GetProjectAffairsPath()
        {
            var details = ParseProjectDetailsFromFile();
            if (!details.TryGetValue("ClientName", out string clientName) || string.IsNullOrWhiteSpace(clientName))
                return null;
            if (!details.TryGetValue("Project Name", out string projectName) || string.IsNullOrWhiteSpace(projectName))
                return null;

            return GetProjectAffairsPath(clientName, projectName);
        }

        /// <summary>
        /// Gets the project Affairs path from the database for the given client and project.
        /// </summary>
        public static string GetProjectAffairsPath(string clientName, string projectName)
        {
            if (string.IsNullOrWhiteSpace(clientName) || string.IsNullOrWhiteSpace(projectName))
                return null;

            string dbPath = Information.SelectedDbPath;
            if (!File.Exists(dbPath))
                return null;

            try
            {
                using (var connection = new SQLiteConnection(string.Format(ConnectionString, dbPath)))
                {
                    connection.Open();
                    const string query = "SELECT Affairs FROM Projects WHERE ClientName = @ClientName AND ProjectName = @ProjectName";
                    using (var command = new SQLiteCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@ClientName", clientName);
                        command.Parameters.AddWithValue("@ProjectName", projectName);
                        var value = command.ExecuteScalar();
                        return value?.ToString()?.Trim();
                    }
                }
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// Returns the folder path for CCF documents: {Affairs}/COSSI/{Year}-DHW replacement/05-CCF-Tableau de Correlation/CCF
        /// </summary>
        public static string GetCCFDocumentsFolder(string affairsPath)
        {
            if (string.IsNullOrWhiteSpace(affairsPath)) return null;
            int year = DateTime.Now.Year;
            return Path.Combine(affairsPath, "COSSI", $"{year}-DHW replacement", "05-CCF-Tableau de Correlation", "CCF");
        }

        /// <summary>
        /// Returns the folder path for TC documents: {Affairs}/COSSI/{Year}-DHW replacement/05-CCF-Tableau de Correlation/TC
        /// </summary>
        public static string GetTCDocumentsFolder(string affairsPath)
        {
            if (string.IsNullOrWhiteSpace(affairsPath)) return null;
            int year = DateTime.Now.Year;
            return Path.Combine(affairsPath, "COSSI", $"{year}-DHW replacement", "05-CCF-Tableau de Correlation", "TC");
        }

        /// <summary>
        /// Returns the folder path for PVRT documents: {Affairs}/COSSI/{Year}-DHW replacement/12-PVRT SSI
        /// </summary>
        public static string GetPVRTDocumentsFolder(string affairsPath)
        {
            if (string.IsNullOrWhiteSpace(affairsPath)) return null;
            int year = DateTime.Now.Year;
            return Path.Combine(affairsPath, "COSSI", $"{year}-DHW replacement", "12-PVRT SSI");
        }

        private static System.Collections.Generic.Dictionary<string, string> ParseProjectDetailsFromFile()
        {
            var details = new System.Collections.Generic.Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string detailsDirectory = Path.Combine(projectDirectory, "ProjectDetails");
                if (!Directory.Exists(detailsDirectory))
                    return details;

                var projectFiles = Directory.GetFiles(detailsDirectory, "*_details.txt")
                    .OrderByDescending(f => new FileInfo(f).LastWriteTime)
                    .ToList();
                if (projectFiles.Count == 0)
                    projectFiles = Directory.GetFiles(detailsDirectory, "Project_details.txt")
                        .OrderByDescending(f => new FileInfo(f).LastWriteTime)
                        .ToList();

                if (projectFiles.Count > 0)
                {
                    foreach (var line in File.ReadAllLines(projectFiles.First()))
                    {
                        var parts = line.Split(new[] { ':' }, 2);
                        if (parts.Length == 2)
                            details[parts[0].Trim()] = parts[1].Trim();
                    }
                }
            }
            catch { /* ignore */ }
            return details;
        }
    }
}
