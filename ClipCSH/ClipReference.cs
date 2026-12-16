using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OleDb;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Drawing;

namespace ClipCSH
{
    public partial class ClipReference : Form
    {
        int op = 1;
        public StreamWriter file, file1;
        public string chemin, feuille;
        public int NbrOP;
        public int Compt = 1;
        int nbr = 1;
        int k = 6;
        public int reference;
        private string CurrentUpdateName = "";
        private HashSet<string> ModifiedModules =
new HashSet<string>();
        Dictionary<string, System.Drawing.Color> ModifiedCells =
            new Dictionary<string, System.Drawing.Color>();

        private HashSet<string> NewModules =
new HashSet<string>();

        private List<string> OriginalCtLines =
new List<string>();


        // Modules start at column M (index 12 in DataGridView)
        private const int ModulesStartIndex = 12;

        public ClipReference()
        {
            InitializeComponent();
 ApplyCompactLook();
        }

// COMPACT-LOOK-V1 
// Visual only: colours, fonts, borders and the legend card. No logic here. 
private GroupBox gbLegend; 

private void ApplyCompactLook() 
{ 
Color formBack = Color.FromArgb(239, 239, 239); 
Color textColor = Color.FromArgb(70, 70, 70); 
Color strong = Color.FromArgb(25, 25, 25); 
Color btnFace = Color.FromArgb(232, 232, 232); 
Color btnEdge = Color.FromArgb(198, 198, 198); 
Color dark = Color.FromArgb(35, 35, 35); 

this.BackColor = formBack; 
GroupBox1.BackColor = formBack; 
GroupBox1.ForeColor = textColor; 

foreach (Control c in GroupBox1.Controls) 
{ 
c.BackColor = formBack; 
c.ForeColor = textColor; 

if (c is TextBox) 
{ 
TextBox tb = (TextBox)c; 
tb.BackColor = Color.White; 
tb.ForeColor = strong; 
tb.BorderStyle = BorderStyle.FixedSingle; 
tb.Font = new Font("Segoe UI", 8.25F, FontStyle.Regular); 
} 
else if (c is Button) 
{ 
Button b = (Button)c; 
b.FlatStyle = FlatStyle.Flat; 
b.FlatAppearance.BorderSize = 1; 
b.FlatAppearance.BorderColor = btnEdge; 
b.FlatAppearance.MouseOverBackColor = Color.FromArgb(240, 240, 240); 
b.BackColor = btnFace; 
b.ForeColor = Color.FromArgb(35, 35, 35); 
b.Font = new Font("Segoe UI", 8.25F, FontStyle.Regular); 
} 
else if (c is Label || c is CheckBox || c is RadioButton) 
{ 
c.Font = new Font("Segoe UI", 8.25F, FontStyle.Regular); 
} 
} 

label8.Font = new Font("Segoe UI", 12F, FontStyle.Bold); 
label8.ForeColor = Color.FromArgb(190, 60, 60); 
Label4.ForeColor = strong; 

StylePrimaryButton(Button3, dark); 
StylePrimaryButton(btn_ct_update, dark); 

dtgr.EnableHeadersVisualStyles = false; 
dtgr.RowTemplate.Height = 20; 
dtgr.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing; 
dtgr.ColumnHeadersHeight = 30; 
dtgr.GridColor = Color.FromArgb(226, 226, 226); 
dtgr.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal; 
dtgr.BorderStyle = BorderStyle.None; 
dtgr.BackgroundColor = Color.White; 

dtgr.DefaultCellStyle.Font = new Font("Segoe UI", 8.25F, FontStyle.Regular); 
dtgr.DefaultCellStyle.BackColor = Color.White; 
dtgr.DefaultCellStyle.ForeColor = Color.FromArgb(30, 30, 30); 
dtgr.DefaultCellStyle.SelectionBackColor = Color.FromArgb(214, 222, 230); 
dtgr.DefaultCellStyle.SelectionForeColor = Color.FromArgb(20, 20, 20); 

dtgr.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(51, 51, 51); 
dtgr.ColumnHeadersDefaultCellStyle.ForeColor = Color.White; 
dtgr.ColumnHeadersDefaultCellStyle.SelectionBackColor = Color.FromArgb(51, 51, 51); 
dtgr.ColumnHeadersDefaultCellStyle.SelectionForeColor = Color.White; 
dtgr.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 8.25F, FontStyle.Bold); 

dtgr.RowHeadersDefaultCellStyle.BackColor = Color.FromArgb(235, 235, 235); 
dtgr.RowHeadersDefaultCellStyle.ForeColor = Color.FromArgb(60, 60, 60); 
dtgr.RowHeadersDefaultCellStyle.Font = new Font("Segoe UI", 8.25F, FontStyle.Regular); 

Panel1.BackColor = formBack; 
Panel1.BorderStyle = BorderStyle.None; 

BuildLegend(); 
} 

private void StylePrimaryButton(Button b, Color face) 
{ 
b.FlatStyle = FlatStyle.Flat; 
b.FlatAppearance.BorderSize = 0; 
b.BackColor = face; 
b.ForeColor = Color.White; 
b.Font = new Font("Segoe UI", 11F, FontStyle.Bold); 
} 

private void BuildLegend() 
{ 
if (gbLegend != null) 
{ 
return; 
} 

gbLegend = new GroupBox(); 
gbLegend.Name = "gbLegend"; 
gbLegend.Text = "Colors"; 
gbLegend.Location = new Point(968, 20); 
gbLegend.Size = new Size(116, 128); 
gbLegend.BackColor = Color.FromArgb(250, 250, 250); 
gbLegend.ForeColor = Color.FromArgb(55, 55, 55); 
gbLegend.Font = new Font("Segoe UI", 8.25F, FontStyle.Regular); 

AddLegendRow(0, "New clip", Color.LightBlue); 
AddLegendRow(1, "New module", Color.LightSkyBlue); 
AddLegendRow(2, "Modified module", Color.LightCoral); 
AddLegendRow(3, "X added", Color.LightGreen); 
AddLegendRow(4, "X removed", Color.Yellow); 
AddLegendRow(5, "Operator changed", Color.Orange); 
AddLegendRow(6, "Group changed", Color.LightPink); 

this.Controls.Add(gbLegend); 
gbLegend.BringToFront(); 
} 

private void AddLegendRow(int index, string caption, Color color) 
{ 
Label swatch = new Label(); 
swatch.Location = new Point(5, 17 + index * 13); 
swatch.Size = new Size(10, 9); 
swatch.BackColor = color; 
swatch.BorderStyle = BorderStyle.FixedSingle; 
gbLegend.Controls.Add(swatch); 

Label name = new Label(); 
name.AutoSize = true; 
name.Location = new Point(19, 14 + index * 13); 
name.Text = caption; 
name.ForeColor = gbLegend.ForeColor; 
name.Font = gbLegend.Font; 
gbLegend.Controls.Add(name); 
} 

        private void ClipReference_Load(object sender, EventArgs e)
        {
            this.Text = "SEWS-E // Central Test Engineering // Clip Generator // DERIVATIVE";

            //this.Text = "SEWS-E // Clip Generator //  CSH";

        }

        private void Button1_Click(object sender, EventArgs e)
        {
            if (OpenFileDialog1.ShowDialog() == DialogResult.OK)
            {
                chemin = OpenFileDialog1.FileName;
                txtfile.Text = chemin;
                LoadExcelSheetNames(chemin, txtfeuille);
            }
        }

        public void LoadExcelSheetNames(
        string excelFilePath,
        System.Windows.Forms.ComboBox comboBox)
        {
            try
            {
                comboBox.Items.Clear();
                ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;

                using (var package = new ExcelPackage(new FileInfo(excelFilePath)))
                {
                    foreach (var worksheet in package.Workbook.Worksheets)
                    {
                        comboBox.Items.Add(worksheet.Name);
                    }
                }

                if (comboBox.Items.Count == 0)
                {
                    MessageBox.Show("No sheet names were added to the ComboBox.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
        }

        private void Button2_Click(object sender, EventArgs e)
        {
            try
            {
                feuille = txtfeuille.Text;
                ouvrir();

                // Modules start from M -> index 12
                ListBox1.Items.Clear();
                for (int k = ModulesStartIndex; k < dtgr.Columns.Count; k++)
                {
                    // Use HeaderText for safety; fallback if empty
                    var header = dtgr.Columns[k].HeaderText;
                    if (string.IsNullOrEmpty(header))
                        header = $"Module{k - ModulesStartIndex + 1}";
                    ListBox1.Items.Add("-" + header);
                }

                reference = ListBox1.Items.Count;
                Label4.Text = reference + " Modules";

                // Distinct operators from operator column (Excel E).
                // If you import "as-is" and column E is the 5th column in your DataGridView,
                // then operator is at index 4 (zero-based).
                ListBox2.Items.Clear();
                for (int y = 0; y < dtgr.Rows.Count; y++)
                {
                    var cell = dtgr.Rows[y].Cells[4]?.Value;
                    if (cell != null)
                        ListBox2.Items.Add(cell);
                }

                // De-duplicate (simple pass; ListBox has no native distinct)
                ListBox2.Sorted = true;
                int i = 0;
                while (i < ListBox2.Items.Count - 1)
                {
                    var a = ListBox2.Items[i]?.ToString();
                    var b = ListBox2.Items[i + 1]?.ToString();
                    if (string.Equals(a, b, StringComparison.OrdinalIgnoreCase))
                    {
                        ListBox2.Items.RemoveAt(i);
                        i = 0;
                    }
                    else
                    {
                        i++;
                    }
                }

                txtMatrix.Text = ListBox2.Items.Count.ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }


        private void Button3_Click(object sender, EventArgs e)
        {
            if (!Directory.Exists("C:\\JobClip"))
            {
                Directory.CreateDirectory("C:\\JobClip");
            }
            else
            {
                Directory.Delete("C:\\JobClip", true);
                Directory.CreateDirectory("C:\\JobClip");
            }

            creationFile();
        }
        void creationFile()
        {
            file = new StreamWriter("C:\\JobClip\\" + txtboard.Text + ".ct", false);
            file.WriteLine("[GENERAL]");
            file.WriteLine("Version=2.12.0");
            file.WriteLine("SequentialTest=FALSE");
            file.WriteLine("PortName=");
            file.WriteLine("Wireless=0");
            file.WriteLine("Board=" + txtboard.Text);
            file.WriteLine("SingleCheck=1");
            file.WriteLine("LedsOnTime=0");
            file.WriteLine("Compiler=Clip configurator 2.12.0");
            file.WriteLine("Traceability=0");
            file.WriteLine("Folder Report=C:\\emdep-2\\Tools\\MultiUserClips\\lib");
            file.WriteLine("Rule Filename=STRVariable_Timestamp");
            file.WriteLine("STRVariable=");
            file.WriteLine("STRVariable_Timestamp=");
            file.WriteLine("ExtraItemAction=SET,@NUM,1,1");
            file.WriteLine("ReleaseDelay=0");
            file.WriteLine("Operators=" + txtMatrix.Text);
            file.WriteLine("Modules=" + reference);

            // Collect groups from column F (index 5)
            var groupsDict = new Dictionary<string, List<int>>();
            for (int r = 0; r < dtgr.Rows.Count; r++)
            {
                string groupVal = (dtgr[5, r].Value ?? "").ToString().Trim();
                if (!string.IsNullOrEmpty(groupVal))
                {
                    if (!groupsDict.ContainsKey(groupVal))
                        groupsDict[groupVal] = new List<int>();
                    groupsDict[groupVal].Add(r + 1); // store Step number (row index + 1)
                }
            }

            file.WriteLine("Groups=" + groupsDict.Count);

            // Write items
            int comp = 1;
            for (int j = 1; j <= dtgr.Rows.Count; j++)
            {
                int r = j - 1;
                file.WriteLine("[Item" + j + "]");

                // Alias = column D + column C
                var colC = (dtgr[2, r].Value ?? "").ToString();
                var colD = (dtgr[3, r].Value ?? "").ToString();
                file.WriteLine("Alias=" + colD + " " + colC);

                file.WriteLine("Picture=C:\\emdep-2\\draw\\" + (dtgr[1, r].Value ?? "").ToString() + ".JPG");
                file.WriteLine("IDENTIFIER=");
                file.WriteLine("WIRELESS=0");

                file.WriteLine("CP1=" + (dtgr[6, r].Value ?? "") + "/" + (dtgr[7, r].Value ?? ""));
                file.WriteLine("CP2=" + (dtgr[8, r].Value ?? "") + "/" + (dtgr[9, r].Value ?? ""));

                var led1 = (dtgr[10, r].Value ?? "").ToString();
                var led2 = (dtgr[11, r].Value ?? "").ToString();
                if (!string.IsNullOrEmpty(led1) && !string.IsNullOrEmpty(led2))
                {
                    file.WriteLine("LED=" + led1 + "/" + led2);
                }
            }

            // Operator section
            //file.WriteLine("[Operator1]");
            //file.WriteLine("Alias=Operator1");
            //file.WriteLine("OutputRelease=-1");
            //file.WriteLine("Screen=0");

            //for (int j = 1; j <= dtgr.Rows.Count; j++)
            //{
            //    int r = j - 1;
            //    var colC = (dtgr[2, r].Value ?? "").ToString();
            //    var colD = (dtgr[3, r].Value ?? "").ToString();
            //    file.WriteLine("Step" + comp + "=" + colD + " " + colC);
            //    comp++;
            //}
            // Operator section
            // Operator section
            for (int opIndex = 0; opIndex < ListBox2.Items.Count; opIndex++)
            {
                string operatorAlias = "Operator" + (opIndex + 1);
                string operatorName = ListBox2.Items[opIndex].ToString();

                file.WriteLine("[" + operatorAlias + "]");
                file.WriteLine("Alias=" + operatorAlias);
                file.WriteLine("OutputRelease=-1");
                file.WriteLine("Screen=0");

                int compt = 1;
                for (int j = 0; j < dtgr.Rows.Count; j++)
                {
                    // Check operator column (index 4)
                    var opCell = (dtgr[4, j].Value ?? "").ToString();
                    if (!string.Equals(opCell, operatorName, StringComparison.OrdinalIgnoreCase))
                        continue; // skip rows not belonging to this operator

                    // Build alias from column D + column C
                    var colC = (dtgr[2, j].Value ?? "").ToString();
                    var colD = (dtgr[3, j].Value ?? "").ToString();
                    file.WriteLine("Step" + compt + "=" + colD + " " + colC);
                    compt++;
                }
            }


            // Modules: start from column M (index 12)
            int m = (int)NumericUpDown1.Value;
            for (int col = 12; col < dtgr.Columns.Count; col++)
            {
                comp = 1;
                var moduleAlias = dtgr.Columns[col].HeaderText;
                if (string.IsNullOrEmpty(moduleAlias))
                    moduleAlias = $"Module{m}";

                file.WriteLine("[Module" + m + "]");
                file.WriteLine("Alias=-" + moduleAlias);

                for (int r = 0; r < dtgr.Rows.Count; r++)
                {
                    string val = (dtgr[col, r].Value ?? "").ToString();
                    if (val.Equals("X", StringComparison.OrdinalIgnoreCase))
                    {
                        var colC = (dtgr[2, r].Value ?? "").ToString();
                        var colD = (dtgr[3, r].Value ?? "").ToString();
                        file.WriteLine("Clip" + comp + "=" + colD + " " + colC);
                        comp++;
                    }
                }
                m++;
            }

            // Groups section at bottom
            foreach (var kvp in groupsDict)
            {
                string groupNum = kvp.Key;
                file.WriteLine("[Group" + groupNum + "]");
                file.WriteLine("Alias=G" + groupNum);

                int clipIndex = 1;
                foreach (var stepNum in kvp.Value)
                {
                    var colC = (dtgr[2, stepNum - 1].Value ?? "").ToString();
                    var colD = (dtgr[3, stepNum - 1].Value ?? "").ToString();
                    string alias = colD + " " + colC;

                    file.WriteLine("Clip" + clipIndex + "=" + alias);
                    clipIndex++;
                }
            }


            file.Close();
            System.Diagnostics.Process.Start("explorer.exe", "C:\\JobClip");
        }
        void ouvrir()
        {
            try
            {
                DataTable dt = new DataTable();

                ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;
                using (var package = new ExcelPackage(new FileInfo(chemin)))
                {
                    var ws = package.Workbook.Worksheets[feuille];
                    if (ws == null)
                    {
                        throw new InvalidOperationException("Selected sheet not found in workbook.");
                    }

                    int lastCol = ws.Dimension.End.Column;
                    int lastRow = ws.Dimension.End.Row;

                    // Build columns directly from the first row of Excel
                    for (int c = 1; c <= lastCol; c++)
                    {
                        string header = ws.Cells[1, c].Text;
                        if (string.IsNullOrEmpty(header))
                            header = "Column" + c;
                        dt.Columns.Add(header);
                    }

                    // Fill rows
                    for (int row = 2; row <= lastRow; row++)
                    {
                        var newRow = dt.NewRow();
                        for (int c = 1; c <= lastCol; c++)
                        {
                            newRow[c - 1] = ws.Cells[row, c].Text;
                        }
                        dt.Rows.Add(newRow);
                    }
                }

                dtgr.DataSource = dt;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        void ouvrir1()
        {
            try
            {
                // Build a DataTable with your new base columns, then module columns from Excel
                DataTable dt = new DataTable();

                // Base headers (12 columns)
                dt.Columns.Add("Sequence");                  // 0
                dt.Columns.Add("SEWS-PN");                   // 1
                dt.Columns.Add("CLIP/CON NAME (HBS)");       // 2
                dt.Columns.Add("TYPE");                      // 3
                dt.Columns.Add("operator");                  // 4
                dt.Columns.Add("group");                     // 5
                dt.Columns.Add("nSlotA");                    // 6
                dt.Columns.Add("nBitA");                     // 7
                dt.Columns.Add("nSlotB");                    // 8
                dt.Columns.Add("nBitB");                     // 9
                dt.Columns.Add("LED-1");                     // 10
                dt.Columns.Add("LED-2");                     // 11

                ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;
                using (var package = new ExcelPackage(new FileInfo(chemin)))
                {
                    var ws = package.Workbook.Worksheets[feuille];
                    if (ws == null)
                    {
                        throw new InvalidOperationException("Selected sheet not found in workbook.");
                    }

                    int lastCol = ws.Dimension.End.Column;
                    int lastRow = ws.Dimension.End.Row;

                    // Add module columns from Excel starting at column M (13)
                    for (int c = 13; c <= lastCol; c++)
                    {
                        string header = ws.Cells[1, c].Text;
                        if (string.IsNullOrEmpty(header))
                            header = "Module" + (c - 12);
                        dt.Columns.Add(header);
                    }

                    // Fill rows
                    for (int row = 2; row <= lastRow; row++)
                    {
                        var newRow = dt.NewRow();

                        // Old matrix mapping to new headers:
                        // 1: operator
                        // 2: txtConector (split to TYPE + CLIP/CON NAME)
                        // 3..8: nSlotA, nBitA, nSlotB, nBitB, LED-Slot, LED-Bit

                        newRow["operator"] = ws.Cells[row, 1].Text;

                        string txtConector = ws.Cells[row, 2].Text;
                        newRow["TYPE"] = ExtractType(txtConector);
                        newRow["CLIP/CON NAME (HBS)"] = ExtractClipConName(txtConector);

                        newRow["nSlotA"] = ws.Cells[row, 3].Text;
                        newRow["nBitA"] = ws.Cells[row, 4].Text;
                        newRow["nSlotB"] = ws.Cells[row, 5].Text;
                        newRow["nBitB"] = ws.Cells[row, 6].Text;
                        newRow["LED-1"] = ws.Cells[row, 7].Text; // was LED-Slot
                        newRow["LED-2"] = ws.Cells[row, 8].Text; // was LED-Bit

                        // New fields (populate as needed)
                        newRow["Sequence"] = row - 1;  // auto sequence example
                        newRow["SEWS-PN"] = "";        // TODO: set real value if available
                        newRow["group"] = "";          // TODO: set real value if available

                        // Module columns from M onward
                        int dtModuleCol = ModulesStartIndex;   // 12
                        for (int c = 13; c <= lastCol; c++, dtModuleCol++)
                        {
                            newRow[dtModuleCol] = ws.Cells[row, c].Text;
                        }

                        dt.Rows.Add(newRow);
                    }
                }

                dtgr.DataSource = dt;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private string ExtractType(string txtConector)
        {
            if (string.IsNullOrEmpty(txtConector)) return "";
            var parts = txtConector.Split(new[] { ' ' }, 2, StringSplitOptions.RemoveEmptyEntries);
            return parts.Length > 0 ? parts[0] : "";
        }

        private void button4_Click(object sender, EventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog();
            ofd.Filter = "CT Files (*.ct)|*.ct|Text Files (*.txt)|*.txt|All Files (*.*)|*.*";

            if (ofd.ShowDialog() != DialogResult.OK)
                return;
            txtfile.Text = ofd.FileName;
            try
            {
                string[] lines = File.ReadAllLines(ofd.FileName);
                OriginalCtLines = lines.ToList();

                Dictionary<string, Dictionary<string, string>> items =
                    new Dictionary<string, Dictionary<string, string>>();

                Dictionary<string, string> clipOperator =
                    new Dictionary<string, string>();

                Dictionary<string, string> clipGroup =
                    new Dictionary<string, string>();

                Dictionary<string, HashSet<string>> modules =
                    new Dictionary<string, HashSet<string>>();

                string currentSection = "";
                string currentModule = "";

                foreach (string rawLine in lines)
                {
                    string line = rawLine.Trim();

                    if (line == null || line.Trim() == "")
                        continue;

                    //-------------------------------------------------
                    // NEW SECTION
                    //-------------------------------------------------
                    if (line.StartsWith("[") && line.EndsWith("]"))
                    {
                        currentSection = line.Trim('[', ']');
                        currentModule = "";

                        if (currentSection.StartsWith(
    "Item",
    StringComparison.OrdinalIgnoreCase))
                        {
                            if (!items.ContainsKey(currentSection))
                                items.Add(
                                    currentSection,
                                    new Dictionary<string, string>(
                                        StringComparer.OrdinalIgnoreCase));
                        }

                        continue;
                    }

                    //-------------------------------------------------
                    // ITEMS
                    //-------------------------------------------------
                    if (currentSection.StartsWith(
    "Item",
    StringComparison.OrdinalIgnoreCase))
                    {
                        int pos = line.IndexOf('=');

                        if (pos > 0)
                        {
                            string key = line.Substring(0, pos);
                            string value = line.Substring(pos + 1);

                            items[currentSection][key] = value;
                        }
                    }

                    //-------------------------------------------------
                    // OPERATORS
                    //-------------------------------------------------
                    else if (currentSection.StartsWith(
                        "Operator",
                        StringComparison.OrdinalIgnoreCase))
                    {
                        Match m = Regex.Match(currentSection, @"Operator(\d+)");

                        if (m.Success && line.StartsWith("Step"))
                        {
                            string opNo = m.Groups[1].Value;

                            int pos = line.IndexOf('=');

                            if (pos > 0)
                            {
                                string alias = line.Substring(pos + 1).Trim();

                                if (!clipOperator.ContainsKey(alias))
                                    clipOperator.Add(alias, opNo);
                            }
                        }
                    }

                    //-------------------------------------------------
                    // GROUPS
                    //-------------------------------------------------
                    else if (currentSection.StartsWith(
                        "Group",
                        StringComparison.OrdinalIgnoreCase))
                    {
                        Match m = Regex.Match(currentSection, @"Group(\d+)");

                        if (m.Success && line.StartsWith("Clip"))
                        {
                            string grpNo = m.Groups[1].Value;

                            int pos = line.IndexOf('=');

                            if (pos > 0)
                            {
                                string alias = line.Substring(pos + 1).Trim();

                                if (!clipGroup.ContainsKey(alias))
                                    clipGroup.Add(alias, grpNo);
                            }
                        }
                    }

                    //-------------------------------------------------
                    // MODULES
                    //-------------------------------------------------
                    else if (currentSection.StartsWith(
                        "Module",
                        StringComparison.OrdinalIgnoreCase))
                    {
                        if (line.StartsWith("Alias="))
                        {
                            currentModule =
                                line.Substring(6).Trim();

                            if (!modules.ContainsKey(currentModule))
                            {
                                modules.Add(currentModule,
                                            new HashSet<string>());
                            }
                        }
                        else if (line.StartsWith("Clip"))
                        {
                            int pos = line.IndexOf('=');

                            if (pos > 0 &&
                                !string.IsNullOrEmpty(currentModule))
                            {
                                string alias =
                                    line.Substring(pos + 1).Trim();

                                modules[currentModule].Add(alias);
                            }
                        }
                    }
                }

                //-------------------------------------------------
                // CREATE TABLE
                //-------------------------------------------------

                DataTable dt = new DataTable();

                dt.Columns.Add("Sequence");
                dt.Columns.Add("SEWS-PN");
                dt.Columns.Add("CLIP/CON NAME (HBS)");
                dt.Columns.Add("TYPE");
                dt.Columns.Add("operator");
                dt.Columns.Add("group");
                dt.Columns.Add("nSlotA");
                dt.Columns.Add("nBitA");
                dt.Columns.Add("nSlotB");
                dt.Columns.Add("nBitB");
                dt.Columns.Add("LED-Slot");
                dt.Columns.Add("LED-Bit");

                foreach (string module in modules.Keys)
                {
                    dt.Columns.Add(module);
                }

                //-------------------------------------------------
                // FILL TABLE
                //-------------------------------------------------

                int seq = 1;

                foreach (var item in items.OrderBy(x =>
                         int.Parse(x.Key.Replace("Item", ""))))
                {
                    DataRow row = dt.NewRow();

                    var data = item.Value;

                    string alias =
                        data.ContainsKey("Alias")
                        ? data["Alias"].Trim()
                        : "";

                    string type = "";
                    string clipName = "";

                    string[] aliasParts =
                        alias.Split(new char[] { ' ' },
                                    2,
                                    StringSplitOptions.RemoveEmptyEntries);

                    if (aliasParts.Length > 0)
                        type = aliasParts[0];

                    if (aliasParts.Length > 1)
                        clipName = aliasParts[1];

                    string pn = "";

                    if (data.ContainsKey("Picture"))
                    {
                        pn = Path.GetFileNameWithoutExtension(
                             data["Picture"]);
                    }

                    string slotA = "";
                    string bitA = "";
                    string slotB = "";
                    string bitB = "";

                    if (data.ContainsKey("CP1"))
                    {
                        string[] cp =
                            data["CP1"].Split('/');

                        if (cp.Length == 2)
                        {
                            slotA = cp[0];
                            bitA = cp[1];
                        }
                    }

                    if (data.ContainsKey("CP2"))
                    {
                        string[] cp =
                            data["CP2"].Split('/');

                        if (cp.Length == 2)
                        {
                            slotB = cp[0];
                            bitB = cp[1];
                        }
                    }

                    string led1 = "";
                    string led2 = "";

                    if (data.ContainsKey("LED"))
                    {
                        string[] led =
                            data["LED"].Split('/');

                        if (led.Length == 2)
                        {
                            led1 = led[0];
                            led2 = led[1];
                        }
                    }

                    row["Sequence"] = seq++;
                    row["SEWS-PN"] = pn;
                    row["CLIP/CON NAME (HBS)"] = clipName;
                    row["TYPE"] = type;

                    row["operator"] =
                        clipOperator.ContainsKey(alias)
                        ? clipOperator[alias]
                        : "";

                    row["group"] =
                        clipGroup.ContainsKey(alias)
                        ? clipGroup[alias]
                        : "";

                    row["nSlotA"] = slotA;
                    row["nBitA"] = bitA;
                    row["nSlotB"] = slotB;
                    row["nBitB"] = bitB;
                    row["LED-Slot"] = led1;
                    row["LED-Bit"] = led2;

                    //-------------------------------------------------
                    // MODULE X
                    //-------------------------------------------------

                    foreach (var module in modules)
                    {
                        if (module.Value.Contains(alias))
                            row[module.Key] = "X";
                        else
                            row[module.Key] = "";
                    }

                    dt.Rows.Add(row);
                }

                //-------------------------------------------------
                // DISPLAY
                //-------------------------------------------------

                dtgr.DataSource = dt;

                ListBox1.Items.Clear();

                foreach (var module in modules.Keys)
                {
                    ListBox1.Items.Add(module);
                }

                reference = modules.Count;
                Label4.Text = reference + " Modules";

                ListBox2.Items.Clear();

                foreach (string op in clipOperator.Values.Distinct())
                {
                    ListBox2.Items.Add(op);
                }

                txtMatrix.Text = ListBox2.Items.Count.ToString();

                MessageBox.Show("CT File Imported Successfully");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }



        private string ExtractClipConName(string txtConector)
        {
            if (string.IsNullOrEmpty(txtConector)) return "";
            var parts = txtConector.Split(new[] { ' ' }, 2, StringSplitOptions.RemoveEmptyEntries);
            return parts.Length > 1 ? parts[1] : "";
        }


        // If used, update to modules start at 12
        void steep(int p)
        {
            int k = ModulesStartIndex;
            file.WriteLine("[Module" + p + "]");
            file.WriteLine("Alias=" + dtgr.Columns[k].HeaderCell.Value);
            int comp = 1;
            for (int i = 0; i < dtgr.Rows.Count; i++)
            {
                string val = dtgr[k, i].Value?.ToString();
                if (val == "X" || val == "x")
                {
                    file.WriteLine("Clip" + comp + "=" + dtgr[2, i].Value); // use alias column (index 2)
                    comp++;
                }
            }
        }


        private DataTable LoadExcelMatrix()
        {
            DataTable dt = new DataTable();

            ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;

            using (var package = new ExcelPackage(new FileInfo(chemin)))
            {
                var ws = package.Workbook.Worksheets[feuille];

                if (ws == null)
                    throw new Exception("Sheet not found.");

                int lastCol = ws.Dimension.End.Column;
                int lastRow = ws.Dimension.End.Row;

                for (int c = 1; c <= lastCol; c++)
                {
                    string header = ws.Cells[1, c].Text;

                    if (string.IsNullOrEmpty(header))
                        header = "Column" + c;

                    dt.Columns.Add(header);
                }

                for (int row = 2; row <= lastRow; row++)
                {
                    DataRow newRow = dt.NewRow();

                    for (int c = 1; c <= lastCol; c++)
                    {
                        newRow[c - 1] = ws.Cells[row, c].Text;
                    }

                    dt.Rows.Add(newRow);
                }
            }

            return dt;
        }

        private string GetClipKey(DataRow row)
        {
            return row["TYPE"].ToString().Trim() +
                   "|" +
                   row["CLIP/CON NAME (HBS)"].ToString().Trim();
        }

        private bool ValidateClip(DataRow row)
        {
            return
                !string.IsNullOrEmpty(row["nSlotA"].ToString()) &&
                !string.IsNullOrEmpty(row["nBitA"].ToString()) &&
                !string.IsNullOrEmpty(row["nSlotB"].ToString()) &&
                !string.IsNullOrEmpty(row["nBitB"].ToString());
        }

        private void AddModule(
    DataTable ctTable,
    string moduleName)
        {
            if (!ctTable.Columns.Contains(moduleName))
            {
                ctTable.Columns.Add(moduleName);

                if (!ListBox1.Items.Contains(moduleName))
                    ListBox1.Items.Add(moduleName);
            }
        }

        private void button5_Click(object sender, EventArgs e)
        {
            try
            {
                //-------------------------------------------------
                // CT MUST BE LOADED FIRST
                //-------------------------------------------------

                if (dtgr.DataSource == null)
                {
                    MessageBox.Show("Please import CT file first.");
                    return;
                }

                //-------------------------------------------------
                // SELECT EXCEL MATRIX
                //-------------------------------------------------

                OpenFileDialog ofd = new OpenFileDialog();
                ofd.Filter = "Excel Files (*.xlsx)|*.xlsx|Excel Files (*.xls)|*.xls";

                if (ofd.ShowDialog() != DialogResult.OK)
                    return;

                chemin = ofd.FileName;
                txtM.Text = chemin;

                //-------------------------------------------------
                // LOAD SHEETS
                //-------------------------------------------------

                ExcelPackage.LicenseContext =
                    OfficeOpenXml.LicenseContext.NonCommercial;

                using (var package =
                    new ExcelPackage(new FileInfo(chemin)))
                {
                    if (package.Workbook.Worksheets.Count == 1)
                    {
                        feuille =
                            package.Workbook.Worksheets[0].Name;
                    }
                    else
                    {
                        Form frm = new Form();

                        frm.Text = "Select Worksheet";
                        frm.Width = 300;
                        frm.Height = 120;

                        System.Windows.Forms.ComboBox cmb =
                            new System.Windows.Forms.ComboBox();

                        cmb.Left = 10;
                        cmb.Top = 10;
                        cmb.Width = 250;

                        foreach (var ws in package.Workbook.Worksheets)
                        {
                            cmb.Items.Add(ws.Name);
                        }

                        cmb.SelectedIndex = 0;

                        System.Windows.Forms.Button btnOk =
                            new System.Windows.Forms.Button();

                        btnOk.Text = "OK";
                        btnOk.Left = 100;
                        btnOk.Top = 40;
                        btnOk.DialogResult = DialogResult.OK;

                        frm.Controls.Add(cmb);
                        frm.Controls.Add(btnOk);

                        frm.AcceptButton = btnOk;

                        if (frm.ShowDialog() != DialogResult.OK)
                            return;

                        feuille = cmb.Text;
                    }
                }

                //-------------------------------------------------
                // LOAD TABLES
                //-------------------------------------------------

                DataTable ctTable =
                    (DataTable)dtgr.DataSource;

                DataTable excelTable =
                    LoadExcelMatrix();
                if (!ValidateBoardDefinitions(excelTable))
                {
                    return;
                }
                //-------------------------------------------------
                // VALIDATION
                //-------------------------------------------------

                if (!PreValidateCtVsMatrix(
                        ctTable,
                        excelTable))
                {
                    return;
                }

                //-------------------------------------------------
                // COMPARE
                //-------------------------------------------------

                MergeExcelWithCt(
                    ctTable,
                    excelTable);

                MessageBox.Show(
                    "Comparison completed successfully.");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        private int AddClip(
    DataTable ctTable,
    DataRow excelRow)
        {
            DataRow newRow = ctTable.NewRow();

            for (int c = 0; c < 12; c++)
            {
                newRow[c] = excelRow[c];
            }

            ctTable.Rows.Add(newRow);

            return ctTable.Rows.Count - 1;
        }
        private bool PreValidateCtVsMatrix(
    DataTable ctTable,
    DataTable excelTable)
        {
            Dictionary<string, DataRow> ctRows =
                new Dictionary<string, DataRow>();
            bool identificationDifferenceFound = false;
            bool operatorGroupDifferenceFound = false;
            bool sequenceDifferenceFound = false;

            List<DataRow> operatorGroupRows =
                new List<DataRow>();

            foreach (DataRow row in ctTable.Rows)
            {
                string key = GetClipKey(row);

                if (!ctRows.ContainsKey(key))
                    ctRows.Add(key, row);
            }

            foreach (DataRow excelRow in excelTable.Rows)
            {
                string key = GetClipKey(excelRow);

                //-----------------------------------------
                // NEW CLIP
                //-----------------------------------------

                if (!ctRows.ContainsKey(key))
                {
                    DialogResult dr =
                        MessageBox.Show(
                            "New Clip detected :" +
                            Environment.NewLine +
                            excelRow["TYPE"] + " " +
                            excelRow["CLIP/CON NAME (HBS)"] +
                            Environment.NewLine +
                            Environment.NewLine +
                            "Do you want to continue ?",
                            "New Clip",
                            MessageBoxButtons.YesNo,
                            MessageBoxIcon.Question);

                    if (dr == DialogResult.No)
                        return false;

                    continue;
                }

                DataRow ctRow = ctRows[key];

                //----------------------------------------------------
                // SEWS-PN CHECK
                //----------------------------------------------------

                if (ctRow["SEWS-PN"].ToString().Trim() !=
                    excelRow["SEWS-PN"].ToString().Trim())
                {
                    DialogResult dr =
                        MessageBox.Show(
                            "SEWS-PN mismatch found." +
                            Environment.NewLine +
                            Environment.NewLine +
                            "Clip : " + key +
                            Environment.NewLine +
                            Environment.NewLine +
                            "Clip Test Program : " +
                            ctRow["SEWS-PN"] +
                            Environment.NewLine +
                            "Clip Matrix : " +
                            excelRow["SEWS-PN"] +
                            Environment.NewLine +
                            Environment.NewLine +
                            "Update according to Clip Matrix ?",
                            "SEWS-PN Difference",
                            MessageBoxButtons.YesNo,
                            MessageBoxIcon.Question);

                    if (dr == DialogResult.Yes)
                    {
                        ctRow["SEWS-PN"] =
                            excelRow["SEWS-PN"];
                    }
                }


                //----------------------------------------------------
                // GROUP / OPERATOR CHECK
                //----------------------------------------------------

                if (ctRow["operator"].ToString().Trim() !=
                    excelRow["operator"].ToString().Trim()
                    ||
                    ctRow["group"].ToString().Trim() !=
                    excelRow["group"].ToString().Trim())
                {
                    operatorGroupDifferenceFound = true;

                    operatorGroupRows.Add(excelRow);
                }

                //----------------------------------------------------
                // SEQUENCE CHECK
                //----------------------------------------------------

                if (ctRow["Sequence"].ToString().Trim() !=
                    excelRow["Sequence"].ToString().Trim())
                {
                    sequenceDifferenceFound = true;
                }

                //----------------------------------------------------
                // IDENTIFICATION CHECK
                //----------------------------------------------------

                if (ctRow["TYPE"].ToString().Trim() !=
                    excelRow["TYPE"].ToString().Trim()
                    ||
                    ctRow["CLIP/CON NAME (HBS)"].ToString().Trim() !=
                    excelRow["CLIP/CON NAME (HBS)"].ToString().Trim())
                {
                    identificationDifferenceFound = true;
                }

                //-----------------------------------------
                // BOARD DEFINITION CHECK
                //-----------------------------------------

                string[] boardFields =
                {
            "nSlotA",
            "nBitA",
            "nSlotB",
            "nBitB",
            "LED-Slot",
            "LED-Bit"
        };

                foreach (string field in boardFields)
                {
                    string ctValue =
                        ctRow[field].ToString().Trim();

                    string excelValue =
                        excelRow[field].ToString().Trim();

                    if (ctValue != excelValue)
                    {
                        MessageBox.Show(
                            "Board Definition is not compatible." +
                            Environment.NewLine +
                            Environment.NewLine +
                            "Clip : " + key +
                            Environment.NewLine +
                            "Field : " + field +
                            Environment.NewLine +
                            Environment.NewLine +
                            "Clip Test Program : " +
                            ctValue +
                            Environment.NewLine +
                            "Clip Matrix : " +
                            excelValue +
                            Environment.NewLine +
                            Environment.NewLine +
                            "Import cancelled.",
                            "Board Definition Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error);

                        return false;
                    }
                }
            }

            //----------------------------------------------------
            // SEQUENCE QUESTION
            //----------------------------------------------------

            if (sequenceDifferenceFound)
            {
                DialogResult dr =
                    MessageBox.Show(
                        "Sequence changes have been detected."
                        + Environment.NewLine +
                        Environment.NewLine +
                        "Do you want to update the sequence according to the Clip Matrix?",
                        "Sequence Update",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question);

                if (dr == DialogResult.Yes)
                {
                    foreach (DataRow excelRow in excelTable.Rows)
                    {
                        string key = GetClipKey(excelRow);

                        if (!ctRows.ContainsKey(key))
                            continue;

                        DataRow ctRow = ctRows[key];

                        ctRow["Sequence"] =
                            excelRow["Sequence"];
                    }

                    //-----------------------------------------
                    // SORT TABLE BY SEQUENCE
                    //-----------------------------------------

                    DataTable sortedTable =
                        ctTable.AsEnumerable()
                               .OrderBy(r => Convert.ToInt32(r["Sequence"]))
                               .CopyToDataTable();

                    ctTable.Clear();

                    foreach (DataRow row in sortedTable.Rows)
                    {
                        ctTable.ImportRow(row);
                    }

                    //                DataTable sortedTable =
                    //ctTable.AsEnumerable()
                    //       .OrderBy(r => Convert.ToInt32(r["Sequence"]))
                    //       .CopyToDataTable();

                    //                dtgr.DataSource = sortedTable;


                    RichTextBox1.AppendText(
    "[SEQUENCE UPDATED]" +
    Environment.NewLine +
    "Sequence order updated according to the Clip Matrix." +
    Environment.NewLine +
    Environment.NewLine);
                    dtgr.DataSource = ctTable;
                }
            }
            //----------------------------------------------------
            // IDENTIFICATION QUESTION
            //----------------------------------------------------

            if (identificationDifferenceFound)
            {
                DialogResult dr =
                    MessageBox.Show(
                        "Sequence / Type / Clip Name differences found."
                        +
                        Environment.NewLine +
                        Environment.NewLine +
                        "Do you want to update ALL according to Clip Matrix ?",
                        "Identification Difference",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question);

                if (dr == DialogResult.Yes)
                {
                    foreach (DataRow excelRow in excelTable.Rows)
                    {
                        string key = GetClipKey(excelRow);

                        if (!ctRows.ContainsKey(key))
                            continue;

                        DataRow ctRow = ctRows[key];

                        ctRow["Sequence"] =
                            excelRow["Sequence"];

                        ctRow["TYPE"] =
                            excelRow["TYPE"];

                        ctRow["CLIP/CON NAME (HBS)"] =
                            excelRow["CLIP/CON NAME (HBS)"];
                    }
                }
            }

            //----------------------------------------------------
            // GROUP / OPERATOR QUESTION
            //----------------------------------------------------

            if (operatorGroupDifferenceFound)
            {
                string details = "";

                foreach (DataRow excelRow in operatorGroupRows)
                {
                    string key = GetClipKey(excelRow);

                    DataRow ctRow = ctRows[key];

                    string line = key;

                    string oldOperator =
                        ctRow["operator"].ToString().Trim();

                    string newOperator =
                        excelRow["operator"].ToString().Trim();

                    string oldGroup =
                        ctRow["group"].ToString().Trim();

                    string newGroup =
                        excelRow["group"].ToString().Trim();

                    if (oldOperator != newOperator)
                    {
                        if (string.IsNullOrEmpty(newOperator))
                        {
                            line +=
                                " | Operator removed (" +
                                oldOperator + ")";
                        }
                        else if (string.IsNullOrEmpty(oldOperator))
                        {
                            line +=
                                " | Operator added (" +
                                newOperator + ")";
                        }
                        else
                        {
                            line +=
                                " | Operator changed (" +
                                oldOperator +
                                " -> " +
                                newOperator + ")";
                        }
                    }

                    if (oldGroup != newGroup)
                    {
                        if (string.IsNullOrEmpty(newGroup))
                        {
                            line +=
                                " | Group removed (" +
                                oldGroup + ")";
                        }
                        else if (string.IsNullOrEmpty(oldGroup))
                        {
                            line +=
                                " | Group added (" +
                                newGroup + ")";
                        }
                        else
                        {
                            line +=
                                " | Group changed (" +
                                oldGroup +
                                " -> " +
                                newGroup + ")";
                        }
                    }

                    details += line + Environment.NewLine;
                }
                HashSet<string> currentOperators =
    new HashSet<string>();

                foreach (DataRow row in ctTable.Rows)
                {
                    currentOperators.Add(
                        row["operator"].ToString().Trim());
                }

                foreach (DataRow excelRow in operatorGroupRows)
                {
                    string newOperator =
                        excelRow["operator"].ToString().Trim();

                    if (!string.IsNullOrEmpty(newOperator) &&
                        !currentOperators.Contains(newOperator))
                    {
                        RichTextBox1.AppendText(
                            "[NEW OPERATOR]" +
                            Environment.NewLine +
                            "Operator : " +
                            newOperator +
                            Environment.NewLine +
                            Environment.NewLine);

                        currentOperators.Add(newOperator);
                    }
                }
                DialogResult dr =
                    MessageBox.Show(
                        "Operator / Group differences found:"
                        + Environment.NewLine +
                        Environment.NewLine +
                        details +
                        Environment.NewLine +
                        "Update ALL according to Clip Matrix ?",
                        "Operator / Group Difference",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question);

                if (dr == DialogResult.Yes)
                {
                    foreach (DataRow excelRow in operatorGroupRows)
                    {
                        string key = GetClipKey(excelRow);

                        DataRow ctRow = ctRows[key];

                        string oldOperator =
    ctRow["operator"].ToString();

                        string newOperator =
                            excelRow["operator"].ToString();

                        string oldGroup =
                            ctRow["group"].ToString();

                        string newGroup =
                            excelRow["group"].ToString();

                        if (oldOperator != newOperator)
                        {
                            RichTextBox1.AppendText(
                                "[OPERATOR UPDATED]" +
                                Environment.NewLine +
                                "Clip : " +
                                excelRow["TYPE"] + " " +
                                excelRow["CLIP/CON NAME (HBS)"] +
                                Environment.NewLine +
                                "Old Operator : " +
                                oldOperator +
                                Environment.NewLine +
                                "New Operator : " +
                                newOperator +
                                Environment.NewLine +
                                Environment.NewLine);
                            int rowIndex = ctTable.Rows.IndexOf(ctRow);

                            ModifiedCells[
                            rowIndex.ToString() + "|operator"]
                            = System.Drawing.Color.Orange;
                        }

                        if (oldGroup != newGroup)
                        {
                            RichTextBox1.AppendText(
                                "[GROUP UPDATED]" +
                                Environment.NewLine +
                                "Clip : " +
                                excelRow["TYPE"] + " " +
                                excelRow["CLIP/CON NAME (HBS)"] +
                                Environment.NewLine +
                                "Old Group : " +
                                oldGroup +
                                Environment.NewLine +
                                "New Group : " +
                                newGroup +
                                Environment.NewLine +
                                Environment.NewLine);
                            int rowIndex = ctTable.Rows.IndexOf(ctRow);

                            ModifiedCells[
                            rowIndex.ToString() + "|group"]
                            = System.Drawing.Color.LightPink;
                        }

                        ctRow["operator"] =
                            excelRow["operator"];

                        ctRow["group"] =
                            excelRow["group"];
                    }
                }
            }
            return true;
        }
        private void MergeExcelWithCt(
    DataTable ctTable,
    DataTable excelTable)
        {
            //RichTextBox1.Clear();

            int NewClipCount = 0;
            int NewReferenceCount = 0;
            int NewXCount = 0;
            int RemovedXCount = 0;

            if (RichTextBox1.TextLength == 0)
            {
                RichTextBox1.AppendText(
                    "========== COMPARISON REPORT =========="
                    + Environment.NewLine +
                    Environment.NewLine);

                RichTextBox1.AppendText(
                    "========== LEGEND =========="
                    + Environment.NewLine +
                    "Light Blue      : New Clip"
                    + Environment.NewLine +
                    "Light Sky Blue  : New Reference"
                    + Environment.NewLine +
                    "Light Coral     : Modified Reference"
                    + Environment.NewLine +
                    "Green           : Assignment Added"
                    + Environment.NewLine +
                    "Yellow          : Assignment Removed"
                    + Environment.NewLine +
                    "Orange          : Operator Updated"
                    + Environment.NewLine +
                    "Pink            : Group Updated"
                    + Environment.NewLine +
                    "============================"
                    + Environment.NewLine +
                    Environment.NewLine);
            }

            ModifiedModules.Clear();
            NewModules.Clear();
            Dictionary<string, int> ctClips =
                new Dictionary<string, int>();

            for (int i = 0; i < ctTable.Rows.Count; i++)
            {
                ctClips.Add(
                    GetClipKey(ctTable.Rows[i]),
                    i);
            }

            List<int> newRows =
                new List<int>();

            List<string> newModules =
                new List<string>();

            //------------------------------------------------
            // MODULES
            //------------------------------------------------

            for (int c = ModulesStartIndex;
                 c < excelTable.Columns.Count;
                 c++)
            {
                string module =
                    excelTable.Columns[c].ColumnName;

                bool moduleExists = false;

                foreach (DataColumn ctCol in ctTable.Columns)
                {
                    if (NormalizeModuleName(ctCol.ColumnName) ==
                        NormalizeModuleName(module))
                    {
                        moduleExists = true;
                        break;
                    }
                }

                if (!moduleExists)
                {
                    AddModule(ctTable, module);

                    newModules.Add(module);

                    NewModules.Add(module);

                    NewReferenceCount++;

                    RichTextBox1.AppendText(
                        "[NEW REFERENCE]" +
                        Environment.NewLine +
                        "Reference : " + module +
                        Environment.NewLine +
                        Environment.NewLine);

                    ModifiedModules.Add(module);
                }
            }

            //------------------------------------------------
            // CLIPS
            //------------------------------------------------

            foreach (DataRow excelRow in excelTable.Rows)
            {
                string clipKey =
                    GetClipKey(excelRow);

                //--------------------------------------------
                // NEW CLIP
                //--------------------------------------------

                if (!ctClips.ContainsKey(clipKey))
                {
                    if (!ValidateClip(excelRow))
                    {
                        MessageBox.Show(
                            "New clip found : " +
                            excelRow["CLIP/CON NAME (HBS)"]
                            +
                            Environment.NewLine +
                            Environment.NewLine +
                            "Missing test point information." +
                            Environment.NewLine +
                            "Import cancelled.");

                        return;
                    }

                    int newIndex =
                        AddClip(ctTable, excelRow);
                    NewClipCount++;

                    RichTextBox1.AppendText(
                        "[NEW CLIP]" +
                        Environment.NewLine +
                        "Clip : " +
                        excelRow["TYPE"].ToString() +
                        " " +
                        excelRow["CLIP/CON NAME (HBS)"].ToString() +
                        Environment.NewLine +
                        Environment.NewLine);
                    newRows.Add(newIndex);

                    ctClips.Add(
                        clipKey,
                        newIndex);
                }

                //--------------------------------------------
                // UPDATE X
                //--------------------------------------------

                int ctRowIndex =
    ctClips[clipKey];

                for (int c = ModulesStartIndex;
                     c < excelTable.Columns.Count;
                     c++)
                {
                    string excelModule =
                        excelTable.Columns[c].ColumnName;

                    // Find matching CT column
                    string ctModule = null;

                    foreach (DataColumn ctCol in ctTable.Columns)
                    {
                        if (NormalizeModuleName(ctCol.ColumnName) ==
                            NormalizeModuleName(excelModule))
                        {
                            ctModule = ctCol.ColumnName;
                            break;
                        }
                    }

                    // Safety check
                    if (ctModule == null)
                        continue;

                    string excelValue =
                        excelRow[c].ToString();

                    string ctValue =
                        ctTable.Rows[ctRowIndex][ctModule]
                        .ToString();

                    bool excelHasX =
     excelValue.Equals("X",
     StringComparison.OrdinalIgnoreCase);

                    bool ctHasX =
                        ctValue.Equals("X",
                        StringComparison.OrdinalIgnoreCase);

                    // New X found in Excel
                    if (excelHasX && !ctHasX)
                    {
                        // Always copy the X
                        ctTable.Rows[ctRowIndex][ctModule] = "X";

                        // For new reference, do not report assignment
                        if (IsNewModule(ctModule))
                            continue;

                        ModifiedModules.Add(ctModule);

                        string key =
                            ctRowIndex.ToString() +
                            "|" +
                            ctModule;

                        ModifiedCells[key] =
                            System.Drawing.Color.LightGreen;

                        NewXCount++;

                        RichTextBox1.AppendText(
                            "[NEW ASSIGNMENT]" +
                            Environment.NewLine +
                            "Clip : " +
                            excelRow["TYPE"].ToString() +
                            " " +
                            excelRow["CLIP/CON NAME (HBS)"].ToString() +
                            Environment.NewLine +
                            "Reference : " +
                            ctModule +
                            Environment.NewLine +
                            "Clip Test Program : Empty" +
                            Environment.NewLine +
                            "Clip Matrix       : X" +
                            Environment.NewLine +
                            Environment.NewLine);
                    }

                    // X exists in CT but not in Excel
                    else if (!excelHasX && ctHasX)
                    {
                        ctTable.Rows[ctRowIndex][ctModule] = "";
                        if (IsNewModule(ctModule))
                            continue;

                        ModifiedModules.Add(ctModule);

                        string key =
                            ctRowIndex.ToString() +
                            "|" +
                            ctModule;

                        ModifiedCells[key] =
                            System.Drawing.Color.Yellow;

                        RemovedXCount++;

                        RichTextBox1.AppendText(
                            "[ASSIGNMENT REMOVED]" +
                            Environment.NewLine +
                            "Clip : " +
                            excelRow["TYPE"].ToString() +
                            " " +
                            excelRow["CLIP/CON NAME (HBS)"].ToString() +
                            Environment.NewLine +
                            "Reference : " +
                            ctModule +
                            Environment.NewLine +
                            "Clip Test Program : X" +
                            Environment.NewLine +
                            "Clip Matrix       : Empty" +
                            Environment.NewLine +
                            Environment.NewLine);
                    }
                }
            }

            //------------------------------------------------
            // REFRESH GRID
            //------------------------------------------------

            dtgr.DataSource = ctTable;

            foreach (string module in NewModules)
            {
                if (dtgr.Columns.Contains(module))
                {
                    dtgr.Columns[module].DefaultCellStyle.BackColor =
                        System.Drawing.Color.LightSkyBlue;

                    dtgr.Columns[module].HeaderCell.Style.BackColor =
                        System.Drawing.Color.LightSkyBlue;
                }
            }

            //------------------------------------------------
            // COLOR NEW ROWS
            //------------------------------------------------

            foreach (int rowIndex in newRows)
            {
                dtgr.Rows[rowIndex]
                    .DefaultCellStyle.BackColor =
                    System.Drawing.Color.LightBlue;
            }

            //------------------------------------------------
            // COLOR NEW MODULES
            //------------------------------------------------

            foreach (string module in ModifiedModules)
            {
                if (NewModules.Contains(module))
                    continue;

                if (dtgr.Columns.Contains(module))
                {
                    dtgr.Columns[module]
                        .DefaultCellStyle.BackColor =
                        System.Drawing.Color.LightCoral;
                }
            }


            //------------------------------------------------
            // COLOR NEW X
            //------------------------------------------------

            foreach (var item in ModifiedCells)
            {
                string[] parts = item.Key.Split('|');

                int rowIndex =
                    Convert.ToInt32(parts[0]);

                string columnName =
                    parts[1];

                // Do not overwrite color of new references
                if (IsNewModule(columnName))
                    continue;

                dtgr.Rows[rowIndex]
                    .Cells[columnName]
                    .Style.BackColor =
                    item.Value;
            }

            //------------------------------------------------
            // REFRESH OPERATORS
            //------------------------------------------------

            ListBox2.Items.Clear();

            HashSet<string> operatorList =
                new HashSet<string>();

            for (int r = 0; r < ctTable.Rows.Count; r++)
            {
                string op =
                    ctTable.Rows[r]["operator"]
                    .ToString()
                    .Trim();

                if (!string.IsNullOrEmpty(op))
                    operatorList.Add(op);
            }

            foreach (string op in operatorList.OrderBy(x => x))
            {
                ListBox2.Items.Add(op);
            }

            reference = ListBox1.Items.Count;

            Label4.Text =
                reference + " Modules";

            RichTextBox1.AppendText(
    "========== SUMMARY =========="
    + Environment.NewLine +
    "New Clips      : " + NewClipCount
    + Environment.NewLine +
    "New References : " + NewReferenceCount
    + Environment.NewLine +
    "New X Added    : " + NewXCount
    + Environment.NewLine +
    "Removed X      : " + RemovedXCount
    + Environment.NewLine +
    "=============================");
        }

        private void RBUpdate_CheckedChanged(object sender, EventArgs e)
        {
            if (!ConfirmModeChange())
            {
                RBNew.Checked = true;
                return;
            }
            button4.Visible = true;
            button5.Visible = true;
            Button1.Visible = false;
            Button2.Visible = false;
            txtM.Visible = true;
            txtfeuille.Visible = false;
            Label1.Text = "CT Program";
            Label2.Text = "Matrix";
            Button3.Visible = false;
            btn_ct_update.Visible = true;
            checkBox1.Visible = true;

        }

        private void RBNew_CheckedChanged(object sender, EventArgs e)
        {
            checkBox1.Visible = false;
            checkBox1.Checked = false;
            if (!ConfirmModeChange())
            {
                RBNew.Checked = true;
                return;
            }
            button4.Visible = false;
            button5.Visible = false;
            Button1.Visible = true;
            Button2.Visible = true;
            txtM.Visible = false;
            txtfeuille.Visible = true;
            Label1.Text = "Matrix";
            Label2.Text = "Sheet";
            Button3.Visible = true;
            btn_ct_update.Visible = false;
        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox1.Checked == true)
                RichTextBox1.Visible = true;
            else RichTextBox1.Visible = false;
        }

        private void btn_ct_update_Click(
            object sender,
            EventArgs e)
        {
            try
            {
                if (dtgr.Rows.Count == 0)
                {
                    MessageBox.Show(
                        "No data available.");
                    return;
                }

                if (!Directory.Exists(@"C:\JobClip"))
                {
                    Directory.CreateDirectory(
                        @"C:\JobClip");
                }

                if (OriginalCtLines.Count == 0)
                {
                    MessageBox.Show(
                    "Please import a CT Program first.");
                    return;
                }
                CurrentUpdateName =
    Path.GetFileNameWithoutExtension(txtfile.Text)
    +
    "_New Program_"
    +
    DateTime.Now.ToString("ddMMyyyy_HHmm");
                CreateUpdatedCtFile();
                CreateChangesReport();
                MessageBox.Show(
                    "Updated CT Program generated successfully.");

                System.Diagnostics.Process.Start(
                    "explorer.exe",
                    @"C:\JobClip");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private string NormalizeModuleName(string moduleName)
        {
            if (string.IsNullOrEmpty(moduleName))
                return "";

            moduleName = moduleName.Trim();

            while (moduleName.Length > 0 &&
                   !char.IsLetterOrDigit(moduleName[0]))
            {
                moduleName = moduleName.Substring(1);
            }

            return moduleName.ToUpper();
        }

        private bool IsNewModule(string module)
        {
            return NewModules.Contains(module);
        }
        private void CreateUpdatedCtFile()
        {
            string outputFile =
            @"C:\JobClip\" +
            CurrentUpdateName +
            ".ct";

            using (StreamWriter sw =
                new StreamWriter(outputFile, false))
            {
                //--------------------------------------------------
                // KEEP EVERYTHING BEFORE FIRST ITEM
                //--------------------------------------------------

                foreach (string line in OriginalCtLines)
                {
                    if (line.StartsWith("[Item"))
                        break;

                    if (line.StartsWith("Modules="))
                    {
                        sw.WriteLine(
                            "Modules=" +
                            (dtgr.Columns.Count - ModulesStartIndex));
                    }
                    else if (line.StartsWith("Operators="))
                    {
                        HashSet<string> operatorCountList =
                            new HashSet<string>();

                        for (int r = 0; r < dtgr.Rows.Count; r++)
                        {
                            string op =
                                (dtgr[4, r].Value ?? "")
                                .ToString()
                                .Trim();

                            if (!string.IsNullOrEmpty(op))
                                operatorCountList.Add(op);
                        }

                        sw.WriteLine(
                            "Operators=" +
                            operatorCountList.Count);
                    }
                    else if (line.StartsWith("Groups="))
                    {
                        HashSet<string> groupList =
                            new HashSet<string>();

                        for (int r = 0; r < dtgr.Rows.Count; r++)
                        {
                            string grp =
                                (dtgr[5, r].Value ?? "")
                                .ToString()
                                .Trim();

                            if (!string.IsNullOrEmpty(grp))
                                groupList.Add(grp);
                        }

                        sw.WriteLine(
                            "Groups=" +
                            groupList.Count);
                    }
                    else
                    {
                        sw.WriteLine(line);
                    }
                }

                //--------------------------------------------------
                // ITEMS
                //--------------------------------------------------

                for (int j = 1; j <= dtgr.Rows.Count; j++)
                {
                    int r = j - 1;

                    sw.WriteLine("[Item" + j + "]");

                    string clipName =
                        (dtgr[2, r].Value ?? "").ToString();

                    string clipType =
                        (dtgr[3, r].Value ?? "").ToString();

                    sw.WriteLine(
                        "Alias=" +
                        clipType +
                        " " +
                        clipName);

                    sw.WriteLine(
                        "Picture=C:\\emdep-2\\draw\\" +
                        (dtgr[1, r].Value ?? "") +
                        ".JPG");

                    sw.WriteLine("IDENTIFIER=");
                    sw.WriteLine("WIRELESS=0");

                    sw.WriteLine(
                        "CP1=" +
                        (dtgr[6, r].Value ?? "") +
                        "/" +
                        (dtgr[7, r].Value ?? ""));

                    sw.WriteLine(
                        "CP2=" +
                        (dtgr[8, r].Value ?? "") +
                        "/" +
                        (dtgr[9, r].Value ?? ""));

                    string led1 =
                        (dtgr[10, r].Value ?? "").ToString();

                    string led2 =
                        (dtgr[11, r].Value ?? "").ToString();

                    if (!string.IsNullOrEmpty(led1) &&
                        !string.IsNullOrEmpty(led2))
                    {
                        sw.WriteLine(
                            "LED=" +
                            led1 +
                            "/" +
                            led2);
                    }
                }

                //--------------------------------------------------
                // OPERATORS
                //--------------------------------------------------

                List<string> operators =
                    new List<string>();

                for (int r = 0; r < dtgr.Rows.Count; r++)
                {
                    string op =
                        (dtgr[4, r].Value ?? "")
                        .ToString()
                        .Trim();

                    if (!string.IsNullOrEmpty(op) &&
                        !operators.Contains(op))
                    {
                        operators.Add(op);
                    }
                }

                for (int opIndex = 0;
                     opIndex < operators.Count;
                     opIndex++)
                {
                    string operatorAlias =
                        "Operator" + (opIndex + 1);

                    string operatorName =
                        operators[opIndex];

                    sw.WriteLine(
                        "[" +
                        operatorAlias +
                        "]");

                    sw.WriteLine(
                        "Alias=" +
                        operatorAlias);

                    sw.WriteLine(
                        "OutputRelease=-1");

                    sw.WriteLine(
                        "Screen=0");

                    int compt = 1;

                    for (int j = 0;
                         j < dtgr.Rows.Count;
                         j++)
                    {
                        string opCell =
                            (dtgr[4, j].Value ?? "")
                            .ToString()
                            .Trim();

                        if (!string.Equals(
                            opCell,
                            operatorName,
                            StringComparison.OrdinalIgnoreCase))
                            continue;

                        string colC =
                            (dtgr[2, j].Value ?? "")
                            .ToString();

                        string colD =
                            (dtgr[3, j].Value ?? "")
                            .ToString();

                        sw.WriteLine(
                            "Step" +
                            compt +
                            "=" +
                            colD +
                            " " +
                            colC);

                        compt++;
                    }
                }

                //--------------------------------------------------
                // MODULES
                //--------------------------------------------------

                int m = 1;

                for (int col = ModulesStartIndex;
                     col < dtgr.Columns.Count;
                     col++)
                {
                    int comp = 1;

                    string moduleAlias =
                        dtgr.Columns[col].HeaderText;

                    sw.WriteLine(
                        "[Module" + m + "]");

                    //--------------------------------------------------
                    // NEW OR MODIFIED REFERENCES
                    //--------------------------------------------------

                    if (NewModules.Contains(moduleAlias) ||
                        ModifiedModules.Contains(moduleAlias))
                    {
                        string cleanName =
                            NormalizeModuleName(moduleAlias);

                        sw.WriteLine(
                            "Alias=**" +
                            cleanName);
                    }
                    else
                    {
                        sw.WriteLine(
                            "Alias=" +
                            moduleAlias);
                    }

                    //--------------------------------------------------
                    // CLIPS
                    //--------------------------------------------------

                    for (int r = 0;
                         r < dtgr.Rows.Count;
                         r++)
                    {
                        string value =
                            (dtgr[col, r].Value ?? "")
                            .ToString();

                        if (value.Equals(
                            "X",
                            StringComparison.OrdinalIgnoreCase))
                        {
                            string colC =
                                (dtgr[2, r].Value ?? "")
                                .ToString();

                            string colD =
                                (dtgr[3, r].Value ?? "")
                                .ToString();

                            sw.WriteLine(
                                "Clip" +
                                comp +
                                "=" +
                                colD +
                                " " +
                                colC);

                            comp++;
                        }
                    }

                    m++;
                }

                //--------------------------------------------------
                // GROUPS
                //--------------------------------------------------

                var groups =
                    new Dictionary<string, List<int>>();

                for (int r = 0;
                     r < dtgr.Rows.Count;
                     r++)
                {
                    string group =
                        (dtgr[5, r].Value ?? "")
                        .ToString()
                        .Trim();

                    if (string.IsNullOrEmpty(group))
                        continue;

                    if (!groups.ContainsKey(group))
                        groups.Add(
                            group,
                            new List<int>());
                    groups[group].Add(r);
                }

                foreach (var grp in groups)
                {
                    sw.WriteLine(
                        "[Group" +
                        grp.Key +
                        "]");

                    sw.WriteLine(
                        "Alias=G" +
                        grp.Key);

                    int clipIndex = 1;

                    foreach (int row in grp.Value)
                    {
                        string colC =
                            (dtgr[2, row].Value ?? "")
                            .ToString();

                        string colD =
                            (dtgr[3, row].Value ?? "")
                            .ToString();

                        sw.WriteLine(
                            "Clip" +
                            clipIndex +
                            "=" +
                            colD +
                            " " +
                            colC);

                        clipIndex++;
                    }
                }
            }
        }



        private void CreateChangesReport()
        {
            string reportFile =
                @"C:\JobClip\" +
                CurrentUpdateName +
                "_Changes.txt";

            using (StreamWriter sw =
                new StreamWriter(reportFile, false))
            {
                sw.WriteLine(
                    "================================================");

                sw.WriteLine(
                    "CLIP TEST PROGRAM UPDATE REPORT");

                sw.WriteLine(
                    "================================================");

                sw.WriteLine(
                    "Creation Date : " +
                    DateTime.Now.ToString(
                        "dd/MM/yyyy HH:mm:ss"));

                sw.WriteLine(
                "CT Program : " +
                Path.GetFileName(txtfile.Text));

                sw.WriteLine(
                "Clip Matrix : " +
                Path.GetFileName(txtMatrix.Text));

                sw.WriteLine();

                sw.WriteLine(
                    "================================================");

                sw.WriteLine(
                    "CHANGES");

                sw.WriteLine(
                    "================================================");

                sw.WriteLine();

                sw.WriteLine(RichTextBox1.Text);

                sw.WriteLine();

                sw.WriteLine(
                    "================================================");
            }
        }

        private bool ConfirmModeChange()
        {
            if (dtgr.Rows.Count == 0)
                return true;

            DialogResult dr = MessageBox.Show(
                "Changing mode will clear all imported data and any unsaved work."
                + Environment.NewLine
                + Environment.NewLine
                + "Do you want to continue?",
                "Confirm Mode Change",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (dr == DialogResult.No)
                return false;
            
            dtgr.DataSource = null;
            dtgr.Rows.Clear();
            dtgr.Columns.Clear();

            ListBox1.Items.Clear();
            ListBox2.Items.Clear();

            RichTextBox1.Clear();

            txtfile.Clear();
            txtM.Clear();
            txtfeuille.Text = "";

            OriginalCtLines.Clear();
            ModifiedModules.Clear();
            NewModules.Clear();
            ModifiedCells.Clear();

            return true;
        }

        private bool ValidateBoardDefinitions(DataTable excelTable)
        {
            List<string> errors =
                new List<string>();

            HashSet<string> usedPoints =
                new HashSet<string>();

            int rowNumber = 2; // Excel starts at row 2

            foreach (DataRow row in excelTable.Rows)
            {
                string clipName =
                    row["TYPE"].ToString().Trim() + " " +
                    row["CLIP/CON NAME (HBS)"].ToString().Trim();

                int slotA;
                int bitA;
                int slotB;
                int bitB;

                //--------------------------------------------------
                // CONVERSION CHECK
                //--------------------------------------------------

                if (!int.TryParse(row["nSlotA"].ToString(), out slotA) ||
                    !int.TryParse(row["nBitA"].ToString(), out bitA) ||
                    !int.TryParse(row["nSlotB"].ToString(), out slotB) ||
                    !int.TryParse(row["nBitB"].ToString(), out bitB))
                {
                    errors.Add(
                        $"Row {rowNumber} ({clipName}) : Invalid board definition values.");

                    rowNumber++;
                    continue;
                }

                //--------------------------------------------------
                // RULE 1
                // A and B cannot be identical
                //--------------------------------------------------

                if (slotA == slotB &&
                    bitA == bitB)
                {
                    errors.Add(
                        $"Row {rowNumber} ({clipName}) : nSlotA/nBitA cannot equal nSlotB/nBitB ({slotA},{bitA}).");
                }

                //--------------------------------------------------
                // RULE 2
                // Bit range 0-63
                //--------------------------------------------------

                if (bitA < 0 || bitA > 63)
                {
                    errors.Add(
                        $"Row {rowNumber} ({clipName}) : nBitA = {bitA} is outside the allowed range (0-63).");
                }

                if (bitB < 0 || bitB > 63)
                {
                    errors.Add(
                        $"Row {rowNumber} ({clipName}) : nBitB = {bitB} is outside the allowed range (0-63).");
                }

                //--------------------------------------------------
                // RULE 3
                // Test point uniqueness
                //--------------------------------------------------

                string pointA =
                    slotA + "|" + bitA;

                string pointB =
                    slotB + "|" + bitB;

                if (usedPoints.Contains(pointA))
                {
                    errors.Add(
                        $"Row {rowNumber} ({clipName}) : Duplicate test point detected ({slotA},{bitA}).");
                }
                else
                {
                    usedPoints.Add(pointA);
                }

                if (usedPoints.Contains(pointB))
                {
                    errors.Add(
                        $"Row {rowNumber} ({clipName}) : Duplicate test point detected ({slotB},{bitB}).");
                }
                else
                {
                    usedPoints.Add(pointB);
                }

                rowNumber++;
            }

            //--------------------------------------------------
            // DISPLAY ALL ERRORS TOGETHER
            //--------------------------------------------------

            if (errors.Count > 0)
            {
                StringBuilder sb =
                    new StringBuilder();

                sb.AppendLine(
                    "The Clip Matrix contains validation errors.");
                sb.AppendLine();
                sb.AppendLine(
                    "Please correct the following issues:");
                sb.AppendLine();

                foreach (string error in errors)
                {
                    sb.AppendLine("- " + error);
                }

                MessageBox.Show(
                    sb.ToString(),
                    "Clip Matrix Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);

                return false;
            }

            return true;
        }
    }
}
