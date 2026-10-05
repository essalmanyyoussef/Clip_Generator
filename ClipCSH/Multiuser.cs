using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace ClipCSH
{
    public partial class Multiuser : Form
    {
        public Multiuser()
        {
      
            InitializeComponent();
            Theme.ApplyTheme(this);
        }

        private DataTable LoadCtFileToDataTable(string filePath)
        {
            DataTable dataTable = new DataTable();
            dataTable.Columns.Add("Item");
            dataTable.Columns.Add("Alias");
            dataTable.Columns.Add("Picture");
            dataTable.Columns.Add("CP1");
            dataTable.Columns.Add("CP2");

            // Read all lines from the file
            string[] lines = File.ReadAllLines(filePath);

            // Variables to hold parsed data
            string currentItem = null;
            string alias = null;
            string picture = null;
            string cp1 = null;
            string cp2 = null;

            // Parse each line
            foreach (string line in lines)
            {
                if (line.StartsWith("[Item"))
                {
                    // If we're on a new item, add the previous one to the DataTable
                    if (currentItem != null)
                    {
                        dataTable.Rows.Add(currentItem, alias, picture, cp1, cp2);
                    }

                    // Start a new item
                    currentItem = line.Trim(new char[] { '[', ']' });
                    alias = picture = cp1 = cp2 = null; // Reset fields for the new item
                }
                else if (line.StartsWith("ALIAS="))
                {
                    alias = line.Substring("ALIAS=".Length).Trim();
                }
                else if (line.StartsWith("PICTURE="))
                {
                    picture = line.Substring("PICTURE=".Length).Trim();
                }
                else if (line.StartsWith("CP1="))
                {
                    cp1 = line.Substring("CP1=".Length).Trim();
                }
                else if (line.StartsWith("CP2="))
                {
                    cp2 = line.Substring("CP2=".Length).Trim();
                }
            }

            // Add the last item if not null
            if (currentItem != null)
            {
                dataTable.Rows.Add(currentItem, alias, picture, cp1, cp2);
            }

            return dataTable;
        }
        private void LoadCtFileToGridView(string filePath)
        {
            DataTable dataTable = LoadCtFileToDataTable(filePath);
            dataGridView1.DataSource = dataTable;
        }
        private void ctFile_Click(object sender, EventArgs e)
        {
            dataGridView1.DataSource = null;
            dataGridView2.DataSource = null;


            using (OpenFileDialog openFileDialog = new OpenFileDialog())
            {
                openFileDialog.Filter = "CT Files (*.ct)|*.ct";
                openFileDialog.Title = "Select a .ct File";

                // Show the dialog and get result
                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    string filePath = openFileDialog.FileName; // Get the selected file path

                    // Load data into both DataGridViews
                    LoadCtFileToGridView(filePath);
                    LoadCtFilePivotModulesToGridViewWithAlias(filePath);
                }
            }
        }


        private void Multiuser_Load(object sender, EventArgs e)
        {

        }

        

        

 
        private void LoadCtFilePivotModulesToGridViewWithAlias(string filePath)
        {
            DataTable pivotTable = LoadCtFileModulesToPivotTableWithAlias(filePath);
            dataGridView2.DataSource = pivotTable;
        }
        private DataTable LoadCtFileModulesToPivotTableWithAlias(string filePath)
        {
            // Temporary dictionary to store modules with their aliases and clips
            Dictionary<string, List<string>> moduleData = new Dictionary<string, List<string>>();
            Dictionary<string, string> moduleAliases = new Dictionary<string, string>(); // Store aliases for module names

            // Read all lines from the file
            string[] lines = File.ReadAllLines(filePath);

            string currentModule = null;
            string alias = null;

            // Parse each line to gather module data
            foreach (string line in lines)
            {
                if (line.StartsWith("[Module"))
                {
                    currentModule = line.Trim(new char[] { '[', ']' });
                    alias = null;

                    // Add a new module entry in the dictionary if it doesn't exist
                    if (!moduleData.ContainsKey(currentModule))
                    {
                        moduleData[currentModule] = new List<string>();
                    }
                }
                else if (line.StartsWith("Alias="))
                {
                    alias = line.Substring("Alias=".Length).Trim();
                    if (!string.IsNullOrEmpty(alias) && currentModule != null)
                    {
                        moduleAliases[currentModule] = alias; // Store alias for the current module
                    }
                }
                else if (line.StartsWith("Clip"))
                {
                    // Extract clip value and add it to the current module
                    string clip = line.Substring(line.IndexOf('=') + 1).Trim();
                    if (!string.IsNullOrEmpty(currentModule))
                    {
                        moduleData[currentModule].Add(clip);
                    }
                }
            }

            // Determine the maximum number of clips across all modules for row count
            int maxClips = moduleData.Values.Max(clips => clips.Count);

            // Create the pivoted DataTable with alias as column headers
            DataTable pivotTable = new DataTable();
            foreach (var moduleEntry in moduleData)
            {
                string moduleName = moduleEntry.Key;
                string columnName = moduleAliases.ContainsKey(moduleName) ? moduleAliases[moduleName] : moduleName; // Use alias or module name
                pivotTable.Columns.Add(columnName);
            }

            // Populate the pivoted DataTable row by row for each clip
            for (int i = 0; i < maxClips; i++)
            {
                DataRow newRow = pivotTable.NewRow();
                foreach (var moduleEntry in moduleData)
                {
                    string moduleName = moduleEntry.Key;
                    List<string> clips = moduleEntry.Value;
                    string columnName = moduleAliases.ContainsKey(moduleName) ? moduleAliases[moduleName] : moduleName;
                    newRow[columnName] = i < clips.Count ? clips[i] : null; // Add clip or null if no more clips
                }
                pivotTable.Rows.Add(newRow);
            }

            return pivotTable;
        }

    }
}
