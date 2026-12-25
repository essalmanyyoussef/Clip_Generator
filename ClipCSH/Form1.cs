using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using System.Windows.Shapes;
using OfficeOpenXml; // EPPlus Namespace
 

namespace ClipCSH
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
            Theme.ApplyTheme(this);
        }


        public int operatornumber = 1;
        public int groupnumber = 0;
        private void btnupload_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog
            {
                Filter = "Excel Files|*.xls;*.xlsx;*.xlsm",
                Title = "Select an Excel File"
            };

            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                string filePath = openFileDialog.FileName;
                txtpath.Text = filePath;
                DataTable dataTable = LoadExcelToDataTable(filePath);
                // Format the second column
                FormatSecondColumn(dataTable);
                // Update column 5 as requested
                UpdateClipNameColumn(dataTable);
                CollapseEmptyColumns(dataTable); // Collapse empty columns
                dataGridView1.DataSource = dataTable; // Assuming you are using a DataGridView
                BindDataToDataGridView(dataTable);
                DataTable dataTableAll = LoadExcelToDataTable(filePath);
                dataGridView2.DataSource = LoadExcelToDataTableALLModules(filePath);


                int operatorColumnIndex = 2; // Assuming the "Operator" column is at index 2
                operatornumber = GetMaxOperatorNumber(dataGridView1, operatorColumnIndex);
                txtoperator.Text= operatornumber.ToString();
                int groupColumnIndex = 5;
                groupnumber = GetMaxGroupNumber(dataGridView1, groupColumnIndex);
                txtgroups.Text = groupnumber.ToString();
                System.Threading.Thread.Sleep(500);
      


                //Apply numeric sorting to the fourth column
      

                GenerateTextFile(dataGridView1, @"modules.txt");

            }
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            this.Text = "SEWS-E // Central Test Engineering // Clip Generator // CSH";
        }
        private DataTable LoadExcelToDataTable(string filePath)
        {
            // Set the EPPlus License Context before using ExcelPackage
            ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;

            using (ExcelPackage package = new ExcelPackage(new FileInfo(filePath)))
            {
                ExcelWorksheet worksheet = package.Workbook.Worksheets[0];
                DataTable dataTable = new DataTable();

                // Add columns to DataTable
                foreach (var firstRowCell in worksheet.Cells[1, 1, 1, worksheet.Dimension.End.Column])
                {
                    dataTable.Columns.Add(firstRowCell.Text);
                }

                // Add rows to DataTable
                for (int rowNum = 2; rowNum <= worksheet.Dimension.End.Row; rowNum++)
                {
                    ExcelRange row = worksheet.Cells[rowNum, 1, rowNum, worksheet.Dimension.End.Column];
                    DataRow newRow = dataTable.NewRow();
                    foreach (var cell in row)
                    {
                        newRow[cell.Start.Column - 1] = cell.Text;
                    }
                    dataTable.Rows.Add(newRow);
                }

                // Sort the DataTable by the 5th column (index 4) as numeric
                SortDataTableByNumericColumn(dataTable, 4);  // Sort by the 5th column (0-based index)

                return dataTable;
            }
        }

        private void SortDataTableByNumericColumn(DataTable dataTable, int columnIndex)
        {
            // Ensure that we handle non-numeric data gracefully
            var sortedRows = dataTable.AsEnumerable()
                                      .Where(row => double.TryParse(row[columnIndex].ToString(), out _)) // Filter only rows with numeric values
                                      .OrderBy(row => Convert.ToDouble(row[columnIndex]))  // Convert to numeric and sort
                                      .ToList();

            // Create a new DataTable to hold the sorted rows
            DataTable sortedDataTable = dataTable.Clone(); // Clones the structure but not the data

            // Add the sorted rows to the new DataTable
            foreach (var row in sortedRows)
            {
                sortedDataTable.ImportRow(row);
            }

            // Clear existing rows in the original DataTable and import the sorted rows
            dataTable.Rows.Clear();
            foreach (DataRow row in sortedDataTable.Rows)
            {
                dataTable.ImportRow(row);
            }
        }

        private void BindDataToDataGridView(DataTable dataTable)
        {
            // Bind the sorted DataTable to the DataGridView
            dataGridView1.DataSource = dataTable;
        }

        private DataTable LoadExcelToDataTableALLModules(string filePath)
        {
            // Set the EPPlus License Context before using ExcelPackage
            ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;

            using (ExcelPackage package = new ExcelPackage(new FileInfo(filePath)))
            {
                ExcelWorksheet worksheet = package.Workbook.Worksheets[1];
                DataTable dataTable = new DataTable();

                // Add columns to DataTable
                foreach (var firstRowCell in worksheet.Cells[1, 1, 1, worksheet.Dimension.End.Column])
                {
                    dataTable.Columns.Add(firstRowCell.Text);
                }

                // Add rows to DataTable
                for (int rowNum = 2; rowNum <= worksheet.Dimension.End.Row; rowNum++)
                {
                    ExcelRange row = worksheet.Cells[rowNum, 1, rowNum, worksheet.Dimension.End.Column];
                    DataRow newRow = dataTable.NewRow();
                    foreach (var cell in row)
                    {
                        newRow[cell.Start.Column - 1] = cell.Text;
                    }
                    dataTable.Rows.Add(newRow);

   
                }

                return dataTable;
            }
        }
        private void FormatSecondColumn(DataTable dataTable)
        {
            // Check if the second column exists
            if (dataTable.Columns.Count >= 2)
            {
                foreach (DataRow row in dataTable.Rows)
                {
                    if (int.TryParse(row[1].ToString(), out int number))
                    {
                        // Format the number with leading zeros (e.g., 004, 011, etc.)
                        row[1] = number.ToString("D3");
                    }
                }
            }
        }

        // Method to update the fifth column with column 3 + " " + column 1
        private void UpdateClipNameColumn(DataTable dataTable)
        {
            // Ensure columns 1, 3, and 5 exist
            if (dataTable.Columns.Count >= 5)
            {
      
                foreach (DataRow row in dataTable.Rows)
                {
                    string column3Value = row[3].ToString(); // Column 3 is at index 2
                    string column1Value = row[1].ToString(); // Column 1 is at index 0

                    // Set column 5 (index 4) to column 3 + " " + column 1
                    row[6] = $"{column3Value} {column1Value}";
                }
            }
        }
        private void UpdateClipNameColumnReference(DataTable dataTable)
        {
            // Ensure at least 7 columns exist (index 6 is the 7th column)
            if (dataTable.Columns.Count >= 7)
            {
                foreach (DataRow row in dataTable.Rows)
                {
                    string column3Value = row[3].ToString(); // 4th column
                    string column1Value = row[1].ToString(); // 2nd column

                    row[6] = $"{column3Value} {column1Value}";
                }
            }
        }
        private void CollapseEmptyColumnsReference(DataTable dataTable)
        {
            if (dataTable.Columns.Count > 13)
            {
                for (int colIndex = 13; colIndex < dataTable.Columns.Count; colIndex++)
                {
                    bool isColumnEmpty = true;
                    foreach (DataRow row in dataTable.Rows)
                    {
                        if (!string.IsNullOrEmpty(row[colIndex].ToString()))
                        {
                            isColumnEmpty = false;
                            break;
                        }
                    }

                    if (isColumnEmpty)
                    {
                        dataTable.Columns.RemoveAt(colIndex);
                        colIndex--;
                    }
                }
            }
        }
        private void CollapseEmptyColumns(DataTable dataTable)
        {
            for (int colIndex = 13; colIndex < dataTable.Columns.Count; colIndex++) // Column 14 = index 13 (zero-based)
            {
                bool isColumnEmpty = true;

                // Check if the column has any non-empty values
                foreach (DataRow row in dataTable.Rows)
                {
                    if (!string.IsNullOrEmpty(row[colIndex].ToString()))
                    {
                        isColumnEmpty = false;
                        break;
                    }
                }

                // If the column is empty, set the column as hidden (or remove it)
                if (isColumnEmpty)
                {
                    dataTable.Columns.RemoveAt(colIndex); // Remove the empty column
                    colIndex--; // Adjust the index after removal
                }
            }
        }

        public int GetMaxOperatorNumber(DataGridView dataGridView, int operatorColumnIndex)
        {
            int maxOperator = 0;

            // Iterate through each row in the DataGridView
            foreach (DataGridViewRow row in dataGridView.Rows)
            {
                if (row.Cells[operatorColumnIndex].Value != null)
                {
                    // Try to parse the value from the "Operator" column
                    if (int.TryParse(row.Cells[operatorColumnIndex].Value.ToString(), out int operatorNumber))
                    {
                        // Update maxOperator if the current value is greater
                        if (operatorNumber > maxOperator)
                        {
                            maxOperator = operatorNumber;
                        }
                    }
                }
            }

            return maxOperator;
        }
        public int GetMaxGroupNumber(DataGridView dataGridView, int groupColumnIndex)
        {
            int maxgroup = 0;

            // Iterate through each row in the DataGridView
            foreach (DataGridViewRow row in dataGridView.Rows)
            {
                if (row.Cells[groupColumnIndex].Value != null)
                {
                    // Try to parse the value from the "Operator" column
                    if (int.TryParse(row.Cells[groupColumnIndex].Value.ToString(), out int groupNumber))
                    {
                        // Update maxOperator if the current value is greater
                        if (groupNumber > maxgroup)
                        {
                            maxgroup = groupNumber;
                        }
                    }
                }
            }

            return maxgroup;
        }

        public void GenerateTextFile(DataGridView dataGridView, string outputFilePath)
        {
            string boardName = txtboard.Text;

            // Dictionary to store module data
            Dictionary<string, List<string>> modules = new Dictionary<string, List<string>>();
            int moduleCount = 0;

            // HashSet to keep track of written clips
            HashSet<string> writtenClips = new HashSet<string>();

            // Dictionary to keep track of steps per operator based on column "C"
            Dictionary<int, List<string>> operators = new Dictionary<int, List<string>>();
            Dictionary<int, List<string>> groups = new Dictionary<int, List<string>>();
            // Iterate through each row in the DataGridView
            for (int row = 0; row < dataGridView.Rows.Count; row++)
            {
                string clipName = dataGridView.Rows[row].Cells["ClipName"].Value?.ToString();
                int operatorNumber = 0;

                // Assuming column "C" corresponds to index 2 in the DataGridView
                if (int.TryParse(dataGridView.Rows[row].Cells[2].Value?.ToString(), out operatorNumber))
                {
                    // Add the clipName to the respective operator list
                    if (!operators.ContainsKey(operatorNumber))
                    {
                        operators[operatorNumber] = new List<string>();
                    }
                    operators[operatorNumber].Add(clipName);
                }


                // Assuming column "E" corresponds to index 2 in the DataGridView
                if (int.TryParse(dataGridView.Rows[row].Cells[5].Value?.ToString(), out groupnumber))
                {
                    // Add the clipName to the respective operator list
                    if (!groups.ContainsKey(groupnumber))
                    {
                        groups[groupnumber] = new List<string>();
                    }
                    groups[groupnumber].Add(clipName);
                }

                for (int col = 14; col < dataGridView.Columns.Count; col++) // Starting from column N (index 14)
                {
                    string alias = dataGridView.Rows[row].Cells[col].Value?.ToString();

                    if (!string.IsNullOrEmpty(alias) && !string.IsNullOrEmpty(clipName))
                    {
                        if (!modules.ContainsKey(alias))
                        {
                            modules[alias] = new List<string>();
                            moduleCount++;
                        }
                        modules[alias].Add(clipName);
                    }
                }
            }

            // Update the txtmodule TextBox with the number of modules
            txtmodule.Text = moduleCount.ToString();
            txtclips.Text=dataGridView1.Rows.Count.ToString();


            // Write the data to a text file
            using (StreamWriter writer = new StreamWriter(outputFilePath))
            {
                // Write the general information
                writer.WriteLine("[GENERAL]");
                writer.WriteLine("Version=2.55.0");
                writer.WriteLine("SequentialTest=FALSE");
                writer.WriteLine("LocksTest=FALSE");
                writer.WriteLine("PortName=");
                writer.WriteLine("Wireless=0");
                writer.WriteLine($"Board={boardName}");
                writer.WriteLine("SingleCheck=1");
                writer.WriteLine("LedsOnTime=0");
                writer.WriteLine("DefaultPictureFolder=");
                writer.WriteLine("DefaultPictureExtension=");
                writer.WriteLine("Compiler=Clip configurator 2.55.0");
                writer.WriteLine("Screens=1");
                writer.WriteLine("Traceability=1");
                writer.WriteLine("Folder Report=C:\\BackupWTRViewer");
                writer.WriteLine("Rule Filename=STRVariable_Timestamp");
                writer.WriteLine("STRVariable=");
                writer.WriteLine("STRVariable_Timestamp=7");
                writer.WriteLine("ExtraItemAction=SET,@NUM,48,1");
                writer.WriteLine("ExtraItemList=@STR,5");
                writer.WriteLine("ReleaseDelay=0");
                writer.WriteLine("SkipEmptyModulesFilePath=C:\\emdep-2\\Myproject\\Tools\\EMPTY-MODULES.txt");
                writer.WriteLine($"Operators={operatornumber}");
                writer.WriteLine($"Modules={moduleCount}");
                writer.WriteLine($"Groups={txtgroups.Text}");
                writer.WriteLine("Layouts=0");

                HashSet<string> writtenClip = new HashSet<string>();
                int itemIndex = 1;

                for (int row = 0; row < dataGridView.Rows.Count; row++)
                {
                    string clipName = dataGridView.Rows[row].Cells["ClipName"].Value?.ToString()?.Trim().ToUpper();

                    // Skip invalid clip names (if any)
                
                    string nSlotA = dataGridView.Rows[row].Cells["nSlotA"].Value?.ToString();
                    string nBitA = dataGridView.Rows[row].Cells["nBitA"].Value?.ToString();
                    string nSlotB = dataGridView.Rows[row].Cells["nSlotB"].Value?.ToString();
                    string nBitB = dataGridView.Rows[row].Cells["nBitB"].Value?.ToString();
                    string LED1 = dataGridView.Rows[row].Cells["LED-1"].Value?.ToString().Replace(" ", "");
                    string LED2 = dataGridView.Rows[row].Cells["LED-2"].Value?.ToString().Replace(" ", "");

                    // Create a unique identifier based on all relevant fields to avoid duplicates
                    string uniqueIdentifier = $"{clipName}-{nSlotA}-{nBitA}-{nSlotB}-{nBitB}";

                    if (!writtenClip.Contains(uniqueIdentifier))  // Check if the unique identifier has been written
                    {
                        writtenClip.Add(uniqueIdentifier);  // Mark this combination as written

                        string path = dataGridView.Rows[row].Cells["SEWS-PN"].Value?.ToString(); ;  // Empty path value (you can customize this later if needed)

                        writer.WriteLine($"[Item{itemIndex}]");
                        writer.WriteLine($"ALIAS={clipName}");
                        writer.WriteLine("OtherAliases=");
                        if (path.Replace(" ", "") == "")
                        {
                            writer.WriteLine($"PICTURE=");
                        }
                        else
                        {
                            writer.WriteLine($"PICTURE=C:\\emdep-2\\draw\\{path}.JPG");
                        }
                        writer.WriteLine("IDENTIFIER=");
                        writer.WriteLine("WIRELESS=0");
                        writer.WriteLine($"CP1={nSlotA}/{nBitA}");
                        writer.WriteLine($"CP2={nSlotB}/{nBitB}");
                        if (LED1 == "" || LED2 == "")
                        {

                        }
                        else
                        {
                            writer.WriteLine($"LED={LED1}/{LED2}");
                        }
                        writer.WriteLine("CONTINUOUSTEST=0");

                        itemIndex++;
                    }
                }

                // Determine the maximum number of operators based on the values in column "C"
                int maxOperator = operators.Keys.Count > 0 ? operators.Keys.Max() : 0;

                // Write the operator information based on the values in column "C"
                for (int i = 1; i <= maxOperator; i++)
                {
                    writer.WriteLine($"[Operator{i}]");
                    writer.WriteLine($"Alias=Operator{i}");
                    writer.WriteLine("OutputRelease=-1");
                    writer.WriteLine("Screen=0");

                    if (operators.ContainsKey(i))
                    {
                        int stepIndex = 1;
                        foreach (var clip in operators[i])
                        {
                            writer.WriteLine($"Step{stepIndex}={clip}");
                            stepIndex++;
                        }
                    }
                }

                // Write the module information
                int moduleIndex = 1;
                foreach (var module in modules)
                {
                    writer.WriteLine($"[Module{moduleIndex}]");
                    writer.WriteLine($"Alias=*{module.Key}");
                    for (int i = 0; i < module.Value.Count; i++)
                    {
                        writer.WriteLine($"Clip{i + 1}={module.Value[i]}");
                    }
                    moduleIndex++;
                }

                // Determine the maximum number of operators based on the values in column "C"
                int maxGroup = groups.Keys.Count > 0 ? groups.Keys.Max() : 0;

                // Write the operator information based on the values in column "C"
                for (int i = 1; i <= maxGroup; i++)
                {
                    writer.WriteLine($"[Group{i}]");
                    writer.WriteLine($"Alias=group{i}");
       
                    if (groups.ContainsKey(i))
                    {
                        int stepIndex = 1;
                        foreach (var clip in groups[i])
                        {
                            writer.WriteLine($"Clip{stepIndex}={clip}");
                            stepIndex++;
                        }
                    }
                }

            }
        }
        private void button1_Click(object sender, EventArgs e)
        {
          
            using (SaveFileDialog saveFileDialog = new SaveFileDialog())
            {
                saveFileDialog.Filter = "CT files (*.ct)|*.ct";
                saveFileDialog.DefaultExt = "ct";
                saveFileDialog.AddExtension = true;
                saveFileDialog.InitialDirectory = @"C:\Users\souiria\Desktop\ABDOO";
                saveFileDialog.FileName = "modules.ct";

                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    // Generate the text file
                    GenerateTextFile(dataGridView1, saveFileDialog.FileName);
                    
                string fMissinPath = System.IO.Path.GetDirectoryName(saveFileDialog.FileName);

                FindAndListMissingModules($"{fMissinPath}\\EMPTY-MODULES.txt");

                    // Show a message to confirm the file has been saved
                    MessageBox.Show($"The text file '{saveFileDialog.FileName}' has been saved successfully.");

                    // Open the folder where the file is saved
                    string folderPath = System.IO.Path.GetDirectoryName(saveFileDialog.FileName);


                    if (folderPath != null)
                    {
                        Process.Start("explorer.exe", folderPath);
                    }

                    // Log the information after generating the file
                    //LogFileDetails(saveFileDialog.FileName);
                }
            }


        }

        private void FindAndListMissingModules(string outputFilePath)
        {
            // List to store modules from dataGridView2 that are not found in dataGridView1
            List<string> missingModules = new List<string>();

            // Loop through each row in dataGridView2 (only checking the first column)
            foreach (DataGridViewRow row in dataGridView2.Rows)
            {
                // Get the module value from the first column of dataGridView2
                string moduleValue = row.Cells[0].Value?.ToString();

                // Skip if the module value is empty or null
                if (string.IsNullOrEmpty(moduleValue))
                    continue;

                // Flag to determine if the module is found in dataGridView1 from column 13 onward
                bool moduleFound = false;

                // Loop through each row in dataGridView1 and search columns from index 13 onward
                foreach (DataGridViewRow rowInGrid1 in dataGridView1.Rows)
                {
                    for (int col = 13; col < dataGridView1.Columns.Count; col++)
                    {
                        string cellValue = rowInGrid1.Cells[col].Value?.ToString();

                        // If module is found, set flag to true and break out of inner loops
                        if (moduleValue == cellValue)
                        {
                            moduleFound = true;
                            break;
                        }
                    }
                    if (moduleFound) break; // Break out of row loop if found
                }

                // If the module was not found in any column in dataGridView1, add it to the missingModules list
                if (!moduleFound)
                {
                    missingModules.Add(moduleValue);
                }
            }

            // Write missing modules to a text file
            //string outputFilePath = @"missing_modules.txt";
            using (StreamWriter writer = new StreamWriter(outputFilePath))
            {
                //writer.WriteLine("Modules in DataGridView2 that are not found in DataGridView1:");
                foreach (string module in missingModules)
                {
                    writer.WriteLine(module);
                }
            }
            MessageBox.Show($"Missing modules have been listed in '{outputFilePath}'.");
        }


        // Method to log details into a log file and copy the files with an incremented ID
        private void LogFileDetails(string filePath)
        {
            try
            {
                // Log file path
                string logFilePath = @"C:\Users\souiria\Desktop\ABDOO\log.txt";

                // Folder to store copied files
                string destinationFolder = @"C:\Users\souiria\Desktop\ABDOO\Logs";
                if (!Directory.Exists(destinationFolder))
                {
                    Directory.CreateDirectory(destinationFolder);
                }

                // Get the current username (with domain if applicable)
                string username = WindowsIdentity.GetCurrent().Name;

                // Get the current time
                string timestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

                // Get PC name (hostname)
                string pcName = Environment.MachineName;

                // Retrieve the next ID
                int nextID = GetNextID(logFilePath);

                // Copy the .ct file with the new ID
                string newCTFileName = System.IO.Path.Combine(destinationFolder, $"{nextID}.ct");
                File.Copy(filePath, newCTFileName, true);

                // Copy the Excel file with the same ID
                string excelFilePath = txtpath.Text; // Get the path from the TextBox
                if (File.Exists(excelFilePath))
                {
                    string newExcelFileName = System.IO.Path.Combine(destinationFolder, $"{nextID}.xlsx");
                    File.Copy(excelFilePath, newExcelFileName, true);
                }
                else
                {
                    MessageBox.Show($"Excel file not found: {excelFilePath}");
                }

                // Prepare log details
                string logDetails = $"ID: {nextID}, " +
                                    $"Username: {username}, " +
                                    $"Time: {timestamp}, " +
                                    $"CT File Path: {filePath}, " +
                                    $"Copied CT File Path: {newCTFileName}, " +
                                    $"Excel File Path: {excelFilePath}, " +
                                    $"Copied Excel File Path: {System.IO.Path.Combine(destinationFolder, $"{nextID}.xlsx")}, " +
                                    $"Board Name: {txtboard.Text}, " +
                                    $"Clips: {txtclips.Text}, " +
                                    $"Modules: {txtmodule.Text}, " +
                                    $"Operators: {txtoperator.Text}, " +
                                    $"PC Name: {pcName}";

                // Write the log to a file
                using (StreamWriter writer = new StreamWriter(logFilePath, true)) // true to append to the file
                {
                    writer.WriteLine(logDetails);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error logging details: {ex.Message}");
            }
        }

        // Method to get the next ID for logging
        private int GetNextID(string logFilePath)
        {
            int lastID = 0;

            // Check if the log file exists
            if (File.Exists(logFilePath))
            {
                // Read all lines from the log file
                var lines = File.ReadAllLines(logFilePath);

                // Loop through the lines in reverse to find the last ID
                for (int i = lines.Length - 1; i >= 0; i--)
                {
                    var line = lines[i];
                    if (line.StartsWith("ID:"))
                    {
                        // Extract the ID value
                        string[] parts = line.Split(',');
                        if (int.TryParse(parts[0].Replace("ID:", "").Trim(), out int parsedID))
                        {
                            lastID = parsedID;
                            break;
                        }
                    }
                }
            }

            // Return the next ID
            return lastID + 1;
        }


        //////////////////////////////////////////////////// reverse data
        ///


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
            //

            string filePath = @"C:\Users\souiria\Downloads\test omar\modules.ct"; // Specify the correct path to your .ct file
            LoadCtFileToGridView(filePath);
        }

        private void button2_Click(object sender, EventArgs e)
        {
            Multiuser form2 = new Multiuser();
            form2.ShowDialog();
        }
        public void GenerateTextFileReference(DataGridView dataGridView, string outputFilePath)
        {
            string boardName = txtboard.Text;

            // Dictionary to store reference data
            Dictionary<string, List<string>> references = new Dictionary<string, List<string>>();
            int referenceCount = 0;

            HashSet<string> writtenClips = new HashSet<string>();
            Dictionary<int, List<string>> operators = new Dictionary<int, List<string>>();
            Dictionary<int, List<string>> groups = new Dictionary<int, List<string>>();

            // 🔹 Step 1: Collect references dynamically
            for (int row = 0; row < dataGridView.Rows.Count; row++)
            {
                string clipName = dataGridView.Rows[row].Cells[5].Value?.ToString();

                if (int.TryParse(dataGridView.Rows[row].Cells[2].Value?.ToString(), out int operatorNumber))
                {
                    if (!operators.ContainsKey(operatorNumber))
                        operators[operatorNumber] = new List<string>();
                    operators[operatorNumber].Add(clipName);
                }

                if (int.TryParse(dataGridView.Rows[row].Cells[5].Value?.ToString(), out int groupNumber))
                {
                    if (!groups.ContainsKey(groupNumber))
                        groups[groupNumber] = new List<string>();
                    groups[groupNumber].Add(clipName);
                }

                // Collect references from SEWS-PN column (or other reference columns)
                string reference = dataGridView.Rows[row].Cells["SEWS-PN"].Value?.ToString();
                if (!string.IsNullOrEmpty(reference) && !string.IsNullOrEmpty(clipName))
                {
                    if (!references.ContainsKey(reference))
                    {
                        references[reference] = new List<string>();
                        referenceCount++;
                    }
                    references[reference].Add(clipName);
                }
            }

            txtmodule.Text = referenceCount.ToString();
            txtclips.Text = dataGridView.Rows.Count.ToString();

            // 🔹 Step 2: Write to file
            using (StreamWriter writer = new StreamWriter(outputFilePath))
            {
                writer.WriteLine("[GENERAL]");
                writer.WriteLine("Version=2.55.0");
                writer.WriteLine("SequentialTest=FALSE");
                writer.WriteLine("LocksTest=FALSE");
                writer.WriteLine($"Board={boardName}");
                writer.WriteLine($"Operators={operators.Keys.Count}");
                writer.WriteLine($"References={referenceCount}");
                writer.WriteLine($"Groups={txtgroups.Text}");
                writer.WriteLine("Layouts=0");

                int itemIndex = 1;
                foreach (DataGridViewRow row in dataGridView.Rows)
                {
                    if (row.IsNewRow) continue;

                    string clipName = row.Cells["ClipName"].Value?.ToString()?.Trim().ToUpper();
                    string nSlotA = row.Cells["nSlotA"].Value?.ToString();
                    string nBitA = row.Cells["nBitA"].Value?.ToString();
                    string nSlotB = row.Cells["nSlotB"].Value?.ToString();
                    string nBitB = row.Cells["nBitB"].Value?.ToString();
                    string LED1 = row.Cells["LED-1"].Value?.ToString()?.Replace(" ", "");
                    string LED2 = row.Cells["LED-2"].Value?.ToString()?.Replace(" ", "");

                    string uniqueIdentifier = $"{clipName}-{nSlotA}-{nBitA}-{nSlotB}-{nBitB}";
                    if (writtenClips.Contains(uniqueIdentifier)) continue;
                    writtenClips.Add(uniqueIdentifier);

                    writer.WriteLine($"[Item{itemIndex}]");
                    writer.WriteLine($"ALIAS={clipName}");
                    writer.WriteLine("OtherAliases=");
                    writer.WriteLine("PICTURE=");
                    writer.WriteLine("IDENTIFIER=");
                    writer.WriteLine("WIRELESS=0");
                    writer.WriteLine($"CP1={nSlotA}/{nBitA}");
                    writer.WriteLine($"CP2={nSlotB}/{nBitB}");
                    if (!string.IsNullOrEmpty(LED1) && !string.IsNullOrEmpty(LED2))
                        writer.WriteLine($"LED={LED1}/{LED2}");
                    writer.WriteLine("CONTINUOUSTEST=0");

                    // Mark references dynamically
                    foreach (var reference in references.Keys)
                    {
                        bool exists = row.Cells.Cast<DataGridViewCell>()
                            .Any(c => c.Value != null && c.Value.ToString() == reference);
                        writer.WriteLine($"{reference}={(exists ? "X" : "")}");
                    }

                    itemIndex++;
                }

                // Operators
                foreach (var op in operators)
                {
                    writer.WriteLine($"[Operator{op.Key}]");
                    writer.WriteLine($"Alias=Operator{op.Key}");
                    int stepIndex = 1;
                    foreach (var clip in op.Value)
                    {
                        writer.WriteLine($"Step{stepIndex}={clip}");
                        stepIndex++;
                    }
                }

                // Groups
                foreach (var grp in groups)
                {
                    writer.WriteLine($"[Group{grp.Key}]");
                    writer.WriteLine($"Alias=Group{grp.Key}");
                    int stepIndex = 1;
                    foreach (var clip in grp.Value)
                    {
                        writer.WriteLine($"Clip{stepIndex}={clip}");
                        stepIndex++;
                    }
                }

                // References section
                int refIndex = 1;
                foreach (var reference in references)
                {
                    writer.WriteLine($"[Reference{refIndex}]");
                    writer.WriteLine($"Alias={reference.Key}");
                    for (int i = 0; i < reference.Value.Count; i++)
                    {
                        writer.WriteLine($"Clip{i + 1}={reference.Value[i]}");
                    }
                    refIndex++;
                }
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            using (SaveFileDialog saveFileDialog = new SaveFileDialog())
            {
                saveFileDialog.Filter = "CT files (*.ct)|*.ct";
                saveFileDialog.DefaultExt = "ct";
                saveFileDialog.AddExtension = true;
                saveFileDialog.InitialDirectory = @"C:\Users\souiria\Desktop\ABDOO";
                saveFileDialog.FileName = "references.ct";

                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    // Generate the reference-based text file
                    GenerateTextFileReference(dataGridView1, saveFileDialog.FileName);

                    string fMissingPath = System.IO.Path.GetDirectoryName(saveFileDialog.FileName);

      
                    MessageBox.Show($"The reference file '{saveFileDialog.FileName}' has been saved successfully.");

                    string folderPath = System.IO.Path.GetDirectoryName(saveFileDialog.FileName);
                    if (folderPath != null)
                    {
                        Process.Start("explorer.exe", folderPath);
                    }
                }
            }
        }
        private void NormalizeColumnNames(DataTable dataTable)
        {
            foreach (DataColumn col in dataTable.Columns)
            {
                string name = col.ColumnName.Trim().ToUpper();

                if (name == "CLIP NAME" || name == "CLIPNAME" || name == "CLIP_NAME")
                    col.ColumnName = "ClipName";

                if (name == "NSLOTA") col.ColumnName = "nSlotA";
                if (name == "NBITA") col.ColumnName = "nBitA";
                if (name == "NSLOTB") col.ColumnName = "nSlotB";
                if (name == "NBITB") col.ColumnName = "nBitB";
                if (name == "LED-1" || name == "LED1") col.ColumnName = "LED-1";
                if (name == "LED-2" || name == "LED2") col.ColumnName = "LED-2";
                if (name == "SEWS-PN" || name == "SEWSPN") col.ColumnName = "SEWS-PN";
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog
            {
                Filter = "Excel Files|*.xls;*.xlsx;*.xlsm",
                Title = "Select an Excel File"
            };

            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                string filePath = openFileDialog.FileName;
                txtpath.Text = filePath;
                DataTable dataTable = LoadExcelToDataTable(filePath);
                NormalizeColumnNames(dataTable);
                // Format the second column
                FormatSecondColumn(dataTable);
                // Update column 5 as requested
                UpdateClipNameColumnReference(dataTable);
                CollapseEmptyColumnsReference(dataTable); // Collapse empty columns
                dataGridView1.DataSource = dataTable; // Assuming you are using a DataGridView
                BindDataToDataGridView(dataTable);
                DataTable dataTableAll = LoadExcelToDataTable(filePath);
                dataGridView2.DataSource = LoadExcelToDataTableALLModules(filePath);


                int operatorColumnIndex = 2; // Assuming the "Operator" column is at index 2
                operatornumber = GetMaxOperatorNumber(dataGridView1, operatorColumnIndex);
                txtoperator.Text = operatornumber.ToString();
                int groupColumnIndex = 5;
                groupnumber = GetMaxGroupNumber(dataGridView1, groupColumnIndex);
                txtgroups.Text = groupnumber.ToString();
                System.Threading.Thread.Sleep(500);



                //Apply numeric sorting to the fourth column


                GenerateTextFileReference(dataGridView1, @"modules.txt");

            }
        }
    }

}