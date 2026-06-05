using System.Data;
using System.Data.SQLite;
using CableExclusivity.Database;
using CableExclusivity.Services;

namespace CableExclusivity.Forms
{
    public partial class MainForm : Form
    {
        private int selectedId = 0;
        private bool isArabic = true;
        private TextBox txtSpaceName;
        private TextBox txtFrom;
        private TextBox txtTo;
        private TextBox txtStart;
        private TextBox txtEnd;
        private TextBox txtTotal;
        private TextBox txtDrumNo;
        private TextBox txtDrumSerial;
        private TextBox txtRoadName;
        private TextBox txtMV;
        private DateTimePicker dtpDate;
        private TextBox txtRemarks;
        private TextBox txtSearch;
        private DataGridView dgvRoadLengths;
        private Label lblTotalRecords;
        private Label lblTotalLength;
        private Label lblTotalDrums;
        private Label lblCurrentUser;
        private Label lblCurrentDate;
        private Button btnAdd, btnSave, btnEdit, btnDelete, btnSearch, btnImportExcel, btnExportExcel, btnReport, btnRefresh, btnBackup, btnRestore, btnLogout, btnExit, btnLang;

        public MainForm()
        {
            InitializeComponent();
            SetupUI();
        }

        private void SetupUI()
        {
            this.Text = "Cable Exclusivity - Main Dashboard";
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Size = new Size(1400, 800);
            this.BackColor = Color.FromArgb(245, 247, 250);

            // Top Panel
            Panel topPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 60,
                BackColor = Color.FromArgb(15, 76, 129)
            };

            Label lblTitle = new Label
            {
                Text = "Cable Exclusivity",
                Location = new Point(20, 15),
                AutoSize = true,
                Font = new Font("Segoe UI", 16, FontStyle.Bold),
                ForeColor = Color.White
            };
            topPanel.Controls.Add(lblTitle);

            lblCurrentUser = new Label
            {
                Text = $"User: {LoginForm.CurrentUser}",
                Location = new Point(900, 20),
                AutoSize = true,
                Font = new Font("Segoe UI", 9),
                ForeColor = Color.White
            };
            topPanel.Controls.Add(lblCurrentUser);

            lblCurrentDate = new Label
            {
                Text = DateTime.Now.ToString("yyyy-MM-dd"),
                Location = new Point(1100, 20),
                AutoSize = true,
                Font = new Font("Segoe UI", 9),
                ForeColor = Color.White
            };
            topPanel.Controls.Add(lblCurrentDate);

            btnLang = new Button
            {
                Text = "English",
                Location = new Point(1250, 15),
                Size = new Size(80, 30),
                BackColor = Color.FromArgb(30, 136, 229),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9),
                Cursor = Cursors.Hand
            };
            btnLang.Click += BtnLang_Click;
            topPanel.Controls.Add(btnLang);

            this.Controls.Add(topPanel);

            // Left Panel - Input Fields
            Panel leftPanel = new Panel
            {
                Location = new Point(10, 70),
                Size = new Size(350, 600),
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };

            int yPos = 10;

            // Space Name
            Label lblSpaceName = new Label { Text = "Space Name", Location = new Point(10, yPos), AutoSize = true };
            leftPanel.Controls.Add(lblSpaceName);
            yPos += 25;

            txtSpaceName = new TextBox { Location = new Point(10, yPos), Size = new Size(320, 25) };
            leftPanel.Controls.Add(txtSpaceName);
            yPos += 35;

            // From Location
            Label lblFrom = new Label { Text = "From Location", Location = new Point(10, yPos), AutoSize = true };
            leftPanel.Controls.Add(lblFrom);
            yPos += 25;

            txtFrom = new TextBox { Location = new Point(10, yPos), Size = new Size(320, 25) };
            leftPanel.Controls.Add(txtFrom);
            yPos += 35;

            // To Location
            Label lblTo = new Label { Text = "To Location", Location = new Point(10, yPos), AutoSize = true };
            leftPanel.Controls.Add(lblTo);
            yPos += 25;

            txtTo = new TextBox { Location = new Point(10, yPos), Size = new Size(320, 25) };
            leftPanel.Controls.Add(txtTo);
            yPos += 35;

            // Start Point
            Label lblStart = new Label { Text = "Start Point", Location = new Point(10, yPos), AutoSize = true };
            leftPanel.Controls.Add(lblStart);
            yPos += 25;

            txtStart = new TextBox { Location = new Point(10, yPos), Size = new Size(320, 25) };
            txtStart.TextChanged += TxtStart_TextChanged;
            leftPanel.Controls.Add(txtStart);
            yPos += 35;

            // End Point
            Label lblEnd = new Label { Text = "End Point", Location = new Point(10, yPos), AutoSize = true };
            leftPanel.Controls.Add(lblEnd);
            yPos += 25;

            txtEnd = new TextBox { Location = new Point(10, yPos), Size = new Size(320, 25) };
            txtEnd.TextChanged += TxtEnd_TextChanged;
            leftPanel.Controls.Add(txtEnd);
            yPos += 35;

            // Total Length
            Label lblTotal = new Label { Text = "Total Length", Location = new Point(10, yPos), AutoSize = true };
            leftPanel.Controls.Add(lblTotal);
            yPos += 25;

            txtTotal = new TextBox { Location = new Point(10, yPos), Size = new Size(320, 25), ReadOnly = true };
            leftPanel.Controls.Add(txtTotal);
            yPos += 35;

            // Drum No
            Label lblDrumNo = new Label { Text = "Drum No", Location = new Point(10, yPos), AutoSize = true };
            leftPanel.Controls.Add(lblDrumNo);
            yPos += 25;

            txtDrumNo = new TextBox { Location = new Point(10, yPos), Size = new Size(320, 25) };
            leftPanel.Controls.Add(txtDrumNo);
            yPos += 35;

            // Drum Serial
            Label lblDrumSerial = new Label { Text = "Drum Serial", Location = new Point(10, yPos), AutoSize = true };
            leftPanel.Controls.Add(lblDrumSerial);
            yPos += 25;

            txtDrumSerial = new TextBox { Location = new Point(10, yPos), Size = new Size(320, 25) };
            leftPanel.Controls.Add(txtDrumSerial);
            yPos += 35;

            // Road Name
            Label lblRoadName = new Label { Text = "Road Name", Location = new Point(10, yPos), AutoSize = true };
            leftPanel.Controls.Add(lblRoadName);
            yPos += 25;

            txtRoadName = new TextBox { Location = new Point(10, yPos), Size = new Size(320, 25) };
            leftPanel.Controls.Add(txtRoadName);
            yPos += 35;

            // MV
            Label lblMV = new Label { Text = "MV", Location = new Point(10, yPos), AutoSize = true };
            leftPanel.Controls.Add(lblMV);
            yPos += 25;

            txtMV = new TextBox { Location = new Point(10, yPos), Size = new Size(320, 25) };
            leftPanel.Controls.Add(txtMV);
            yPos += 35;

            // Date
            Label lblDate = new Label { Text = "Date", Location = new Point(10, yPos), AutoSize = true };
            leftPanel.Controls.Add(lblDate);
            yPos += 25;

            dtpDate = new DateTimePicker { Location = new Point(10, yPos), Size = new Size(320, 25), Value = DateTime.Now };
            leftPanel.Controls.Add(dtpDate);
            yPos += 35;

            // Remarks
            Label lblRemarks = new Label { Text = "Remarks", Location = new Point(10, yPos), AutoSize = true };
            leftPanel.Controls.Add(lblRemarks);
            yPos += 25;

            txtRemarks = new TextBox { Location = new Point(10, yPos), Size = new Size(320, 50), Multiline = true };
            leftPanel.Controls.Add(txtRemarks);

            this.Controls.Add(leftPanel);

            // Right Panel - DataGridView
            Panel rightPanel = new Panel
            {
                Location = new Point(370, 70),
                Size = new Size(1010, 600),
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };

            dgvRoadLengths = new DataGridView
            {
                Location = new Point(5, 5),
                Size = new Size(1000, 590),
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                ReadOnly = true,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            };
            dgvRoadLengths.CellClick += DgvRoadLengths_CellClick;
            rightPanel.Controls.Add(dgvRoadLengths);

            this.Controls.Add(rightPanel);

            // Bottom Toolbar
            Panel bottomPanel = new Panel
            {
                Location = new Point(10, 680),
                Size = new Size(1370, 100),
                BackColor = Color.FromArgb(245, 247, 250),
                BorderStyle = BorderStyle.FixedSingle
            };

            int btnX = 10;
            int btnY = 10;

            btnAdd = CreateButton("Add", btnX, btnY, 80, 35);
            btnAdd.Click += BtnAdd_Click;
            btnAdd.BackColor = Color.FromArgb(76, 175, 80);
            bottomPanel.Controls.Add(btnAdd);
            btnX += 90;

            btnSave = CreateButton("Save", btnX, btnY, 80, 35);
            btnSave.Click += BtnSave_Click;
            btnSave.BackColor = Color.FromArgb(30, 136, 229);
            bottomPanel.Controls.Add(btnSave);
            btnX += 90;

            btnEdit = CreateButton("Edit", btnX, btnY, 80, 35);
            btnEdit.Click += BtnEdit_Click;
            btnEdit.BackColor = Color.FromArgb(255, 152, 0);
            bottomPanel.Controls.Add(btnEdit);
            btnX += 90;

            btnDelete = CreateButton("Delete", btnX, btnY, 80, 35);
            btnDelete.Click += BtnDelete_Click;
            btnDelete.BackColor = Color.FromArgb(244, 67, 54);
            bottomPanel.Controls.Add(btnDelete);
            btnX += 90;

            btnSearch = CreateButton("Search", btnX, btnY, 80, 35);
            btnSearch.Click += BtnSearch_Click;
            bottomPanel.Controls.Add(btnSearch);
            btnX += 90;

            btnImportExcel = CreateButton("Import", btnX, btnY, 80, 35);
            btnImportExcel.Click += BtnImportExcel_Click;
            bottomPanel.Controls.Add(btnImportExcel);
            btnX += 90;

            btnExportExcel = CreateButton("Export", btnX, btnY, 80, 35);
            btnExportExcel.Click += BtnExportExcel_Click;
            bottomPanel.Controls.Add(btnExportExcel);
            btnX += 90;

            btnRefresh = CreateButton("Refresh", btnX, btnY, 80, 35);
            btnRefresh.Click += BtnRefresh_Click;
            bottomPanel.Controls.Add(btnRefresh);
            btnX += 90;

            btnBackup = CreateButton("Backup", btnX, btnY, 80, 35);
            btnBackup.Click += BtnBackup_Click;
            bottomPanel.Controls.Add(btnBackup);
            btnX += 90;

            btnRestore = CreateButton("Restore", btnX, btnY, 80, 35);
            btnRestore.Click += BtnRestore_Click;
            bottomPanel.Controls.Add(btnRestore);

            // Second row of buttons
            btnX = 10;
            btnY = 50;

            btnLogout = CreateButton("Logout", btnX, btnY, 80, 35);
            btnLogout.Click += BtnLogout_Click;
            btnLogout.BackColor = Color.FromArgb(224, 224, 224);
            bottomPanel.Controls.Add(btnLogout);
            btnX += 90;

            btnExit = CreateButton("Exit", btnX, btnY, 80, 35);
            btnExit.Click += BtnExit_Click;
            btnExit.BackColor = Color.FromArgb(157, 157, 157);
            bottomPanel.Controls.Add(btnExit);

            // Search Box
            Label lblSearchLabel = new Label
            {
                Text = "Search:",
                Location = new Point(250, 60),
                AutoSize = true,
                Font = new Font("Segoe UI", 9)
            };
            bottomPanel.Controls.Add(lblSearchLabel);

            txtSearch = new TextBox
            {
                Location = new Point(310, 55),
                Size = new Size(200, 25)
            };
            bottomPanel.Controls.Add(txtSearch);

            // Dashboard Stats
            lblTotalRecords = new Label
            {
                Text = "Total Records: 0",
                Location = new Point(700, 20),
                AutoSize = true,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 76, 129)
            };
            bottomPanel.Controls.Add(lblTotalRecords);

            lblTotalLength = new Label
            {
                Text = "Total Length: 0",
                Location = new Point(900, 20),
                AutoSize = true,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 76, 129)
            };
            bottomPanel.Controls.Add(lblTotalLength);

            lblTotalDrums = new Label
            {
                Text = "Total Drums: 0",
                Location = new Point(1100, 20),
                AutoSize = true,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 76, 129)
            };
            bottomPanel.Controls.Add(lblTotalDrums);

            this.Controls.Add(bottomPanel);
        }

        private Button CreateButton(string text, int x, int y, int width, int height)
        {
            return new Button
            {
                Text = text,
                Location = new Point(x, y),
                Size = new Size(width, height),
                BackColor = Color.FromArgb(30, 136, 229),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
        }

        private void MainForm_Load(object sender, EventArgs e)
        {
            LoadData();
            LoadDashboard();
        }

        private void LoadData()
        {
            try
            {
                using var con = DatabaseHelper.GetConnection();

                con.Open();

                string query = "SELECT * FROM RoadLengths ORDER BY Id DESC";

                SQLiteDataAdapter da = new SQLiteDataAdapter(query, con);

                DataTable dt = new DataTable();

                da.Fill(dt);

                dgvRoadLengths.DataSource = dt;

                con.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error loading data: " + ex.Message);
            }
        }

        private void LoadDashboard()
        {
            try
            {
                using var con = DatabaseHelper.GetConnection();

                con.Open();

                SQLiteCommand cmd1 = new SQLiteCommand("SELECT COUNT(*) FROM RoadLengths", con);
                lblTotalRecords.Text = "Total Records: " + cmd1.ExecuteScalar().ToString();

                SQLiteCommand cmd2 = new SQLiteCommand("SELECT SUM(TotalLength) FROM RoadLengths", con);
                object result = cmd2.ExecuteScalar();
                lblTotalLength.Text = "Total Length: " + (result != DBNull.Value ? result.ToString() : "0");

                SQLiteCommand cmd3 = new SQLiteCommand("SELECT COUNT(DISTINCT DrumNo) FROM RoadLengths", con);
                lblTotalDrums.Text = "Total Drums: " + cmd3.ExecuteScalar().ToString();

                con.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error loading dashboard: " + ex.Message);
            }
        }

        private void DgvRoadLengths_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0)
                return;

            try
            {
                DataGridViewRow row = dgvRoadLengths.Rows[e.RowIndex];

                selectedId = Convert.ToInt32(row.Cells["Id"].Value);

                txtSpaceName.Text = row.Cells["SpaceName"].Value?.ToString() ?? "";
                txtFrom.Text = row.Cells["FromLocation"].Value?.ToString() ?? "";
                txtTo.Text = row.Cells["ToLocation"].Value?.ToString() ?? "";
                txtStart.Text = row.Cells["StartPoint"].Value?.ToString() ?? "";
                txtEnd.Text = row.Cells["EndPoint"].Value?.ToString() ?? "";
                txtTotal.Text = row.Cells["TotalLength"].Value?.ToString() ?? "";
                txtDrumNo.Text = row.Cells["DrumNo"].Value?.ToString() ?? "";
                txtDrumSerial.Text = row.Cells["DrumSerial"].Value?.ToString() ?? "";
                txtRoadName.Text = row.Cells["RoadName"].Value?.ToString() ?? "";
                txtMV.Text = row.Cells["MV"].Value?.ToString() ?? "";
                txtRemarks.Text = row.Cells["Remarks"].Value?.ToString() ?? "";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error selecting row: " + ex.Message);
            }
        }

        private void BtnAdd_Click(object sender, EventArgs e)
        {
            ClearFields();
            selectedId = 0;
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtRoadName.Text))
                {
                    MessageBox.Show("Please enter road name");
                    return;
                }

                using var con = DatabaseHelper.GetConnection();

                con.Open();

                string sql =
                @"INSERT INTO RoadLengths
                (SpaceName, FromLocation, ToLocation, StartPoint, EndPoint, TotalLength, DrumNo, DrumSerial, RoadName, MV, WorkDate, Remarks)
                VALUES
                (@SpaceName, @FromLocation, @ToLocation, @StartPoint, @EndPoint, @TotalLength, @DrumNo, @DrumSerial, @RoadName, @MV, @WorkDate, @Remarks)";

                SQLiteCommand cmd = new SQLiteCommand(sql, con);

                cmd.Parameters.AddWithValue("@SpaceName", txtSpaceName.Text);
                cmd.Parameters.AddWithValue("@FromLocation", txtFrom.Text);
                cmd.Parameters.AddWithValue("@ToLocation", txtTo.Text);
                cmd.Parameters.AddWithValue("@StartPoint", double.TryParse(txtStart.Text, out double start) ? start : 0);
                cmd.Parameters.AddWithValue("@EndPoint", double.TryParse(txtEnd.Text, out double end) ? end : 0);
                cmd.Parameters.AddWithValue("@TotalLength", double.TryParse(txtTotal.Text, out double total) ? total : 0);
                cmd.Parameters.AddWithValue("@DrumNo", txtDrumNo.Text);
                cmd.Parameters.AddWithValue("@DrumSerial", txtDrumSerial.Text);
                cmd.Parameters.AddWithValue("@RoadName", txtRoadName.Text);
                cmd.Parameters.AddWithValue("@MV", txtMV.Text);
                cmd.Parameters.AddWithValue("@WorkDate", dtpDate.Value.ToString("yyyy-MM-dd"));
                cmd.Parameters.AddWithValue("@Remarks", txtRemarks.Text);

                cmd.ExecuteNonQuery();

                MessageBox.Show("Saved Successfully");

                AuditLogService.Log(LoginForm.CurrentUser, $"Added cable record: {txtRoadName.Text}");

                LoadData();
                LoadDashboard();
                ClearFields();

                con.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error saving: " + ex.Message);
            }
        }

        private void BtnEdit_Click(object sender, EventArgs e)
        {
            try
            {
                if (selectedId == 0)
                {
                    MessageBox.Show("Please select a record to edit");
                    return;
                }

                using var con = DatabaseHelper.GetConnection();

                con.Open();

                string sql =
                @"UPDATE RoadLengths SET
                  SpaceName=@SpaceName, FromLocation=@FromLocation, ToLocation=@ToLocation,
                  StartPoint=@StartPoint, EndPoint=@EndPoint, TotalLength=@TotalLength,
                  DrumNo=@DrumNo, DrumSerial=@DrumSerial, RoadName=@RoadName, MV=@MV, Remarks=@Remarks
                  WHERE Id=@Id";

                SQLiteCommand cmd = new SQLiteCommand(sql, con);

                cmd.Parameters.AddWithValue("@Id", selectedId);
                cmd.Parameters.AddWithValue("@SpaceName", txtSpaceName.Text);
                cmd.Parameters.AddWithValue("@FromLocation", txtFrom.Text);
                cmd.Parameters.AddWithValue("@ToLocation", txtTo.Text);
                cmd.Parameters.AddWithValue("@StartPoint", double.TryParse(txtStart.Text, out double start) ? start : 0);
                cmd.Parameters.AddWithValue("@EndPoint", double.TryParse(txtEnd.Text, out double end) ? end : 0);
                cmd.Parameters.AddWithValue("@TotalLength", double.TryParse(txtTotal.Text, out double total) ? total : 0);
                cmd.Parameters.AddWithValue("@DrumNo", txtDrumNo.Text);
                cmd.Parameters.AddWithValue("@DrumSerial", txtDrumSerial.Text);
                cmd.Parameters.AddWithValue("@RoadName", txtRoadName.Text);
                cmd.Parameters.AddWithValue("@MV", txtMV.Text);
                cmd.Parameters.AddWithValue("@Remarks", txtRemarks.Text);

                cmd.ExecuteNonQuery();

                MessageBox.Show("Updated Successfully");

                AuditLogService.Log(LoginForm.CurrentUser, $"Updated cable record: {txtRoadName.Text}");

                LoadData();
                LoadDashboard();
                ClearFields();

                con.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error editing: " + ex.Message);
            }
        }

        private void BtnDelete_Click(object sender, EventArgs e)
        {
            try
            {
                if (selectedId == 0)
                {
                    MessageBox.Show("Please select a record to delete");
                    return;
                }

                if (MessageBox.Show("Are you sure you want to delete this record?", "Confirm Delete", MessageBoxButtons.YesNo) == DialogResult.No)
                    return;

                using var con = DatabaseHelper.GetConnection();

                con.Open();

                string sql = "DELETE FROM RoadLengths WHERE Id=@Id";

                SQLiteCommand cmd = new SQLiteCommand(sql, con);

                cmd.Parameters.AddWithValue("@Id", selectedId);

                cmd.ExecuteNonQuery();

                MessageBox.Show("Deleted Successfully");

                AuditLogService.Log(LoginForm.CurrentUser, $"Deleted cable record ID: {selectedId}");

                LoadData();
                LoadDashboard();
                ClearFields();

                con.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error deleting: " + ex.Message);
            }
        }

        private void BtnSearch_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtSearch.Text))
                {
                    LoadData();
                    return;
                }

                using var con = DatabaseHelper.GetConnection();

                string query =
                @"SELECT * FROM RoadLengths
                  WHERE RoadName LIKE @search
                  OR DrumNo LIKE @search
                  OR SpaceName LIKE @search
                  OR RoadName LIKE @search";

                SQLiteDataAdapter da = new SQLiteDataAdapter(query, con);

                da.SelectCommand.Parameters.AddWithValue("@search", "%" + txtSearch.Text + "%");

                DataTable dt = new DataTable();

                da.Fill(dt);

                dgvRoadLengths.DataSource = dt;

                AuditLogService.Log(LoginForm.CurrentUser, $"Searched for: {txtSearch.Text}");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error searching: " + ex.Message);
            }
        }

        private void BtnImportExcel_Click(object sender, EventArgs e)
        {
            if (LoginForm.CurrentUserRole != "Administrator")
            {
                MessageBox.Show("You do not have permission to import");
                return;
            }

            OpenFileDialog ofd = new OpenFileDialog();
            ofd.Filter = "Excel Files|*.xlsx;*.xls";

            if (ofd.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    FirstRunService.Run(ofd.FileName);
                    MessageBox.Show("Import completed");
                    LoadData();
                    LoadDashboard();
                    AuditLogService.Log(LoginForm.CurrentUser, "Imported Excel file");
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error importing: " + ex.Message);
                }
            }
        }

        private void BtnExportExcel_Click(object sender, EventArgs e)
        {
            if (LoginForm.CurrentUserRole != "Administrator" && LoginForm.CurrentUserRole != "User")
            {
                MessageBox.Show("You do not have permission to export");
                return;
            }

            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel Files|*.xlsx";
            sfd.FileName = $"CableData_{DateTime.Now:yyyyMMdd_HHmmss}";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    DataTable dt = (DataTable)dgvRoadLengths.DataSource;
                    ExcelExportService.ExportToExcel(dt, sfd.FileName);
                    MessageBox.Show("Exported successfully");
                    AuditLogService.Log(LoginForm.CurrentUser, "Exported to Excel");
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error exporting: " + ex.Message);
                }
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            LoadData();
            LoadDashboard();
        }

        private void BtnBackup_Click(object sender, EventArgs e)
        {
            if (LoginForm.CurrentUserRole != "Administrator")
            {
                MessageBox.Show("You do not have permission to backup");
                return;
            }

            BackupService.BackupDatabase();
            AuditLogService.Log(LoginForm.CurrentUser, "Created backup");
        }

        private void BtnRestore_Click(object sender, EventArgs e)
        {
            if (LoginForm.CurrentUserRole != "Administrator")
            {
                MessageBox.Show("You do not have permission to restore");
                return;
            }

            OpenFileDialog ofd = new OpenFileDialog();
            ofd.Filter = "Database Files|*.db";

            if (ofd.ShowDialog() == DialogResult.OK)
            {
                BackupService.RestoreDatabase(ofd.FileName);
                LoadData();
                LoadDashboard();
                AuditLogService.Log(LoginForm.CurrentUser, "Restored from backup");
            }
        }

        private void BtnLogout_Click(object sender, EventArgs e)
        {
            AuditLogService.Log(LoginForm.CurrentUser, "Logout");

            LoginForm frm = new LoginForm();
            frm.Show();
            this.Close();
        }

        private void BtnExit_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }

        private void BtnLang_Click(object sender, EventArgs e)
        {
            if (isArabic)
            {
                btnAdd.Text = "Add";
                btnSave.Text = "Save";
                btnDelete.Text = "Delete";
                btnSearch.Text = "Search";
                btnExportExcel.Text = "Export";
                btnImportExcel.Text = "Import";
                btnLang.Text = "العربية";
            }
            else
            {
                btnAdd.Text = "إضافة";
                btnSave.Text = "حفظ";
                btnDelete.Text = "حذف";
                btnSearch.Text = "بحث";
                btnExportExcel.Text = "تصدير";
                btnImportExcel.Text = "استيراد";
                btnLang.Text = "English";
            }

            isArabic = !isArabic;
        }

        private void CalculateLength()
        {
            if (double.TryParse(txtStart.Text, out double start) && double.TryParse(txtEnd.Text, out double end))
            {
                txtTotal.Text = (end - start).ToString("N2");
            }
        }

        private void TxtStart_TextChanged(object sender, EventArgs e)
        {
            CalculateLength();
        }

        private void TxtEnd_TextChanged(object sender, EventArgs e)
        {
            CalculateLength();
        }

        private void ClearFields()
        {
            txtSpaceName.Clear();
            txtFrom.Clear();
            txtTo.Clear();
            txtStart.Clear();
            txtEnd.Clear();
            txtTotal.Clear();
            txtDrumNo.Clear();
            txtDrumSerial.Clear();
            txtRoadName.Clear();
            txtMV.Clear();
            txtRemarks.Clear();
            dtpDate.Value = DateTime.Now;
        }
    }
}
