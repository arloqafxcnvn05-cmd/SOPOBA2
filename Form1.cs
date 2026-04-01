using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using LicenseContext = OfficeOpenXml.LicenseContext;

namespace SOPOBA2
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
            ExcelPackage.License.SetNonCommercialPersonal("Hieu");
        }
        string serverName = "10.220.136.83,1734";
        string databaseName = "OOBA1";
        string username = "sa";
        string password = "123456";
        private void LoadData_CheckBox1()
        {
            try
            {
                string model = txtModel.Text.Trim();

                if (string.IsNullOrEmpty(model))
                {
                    MessageBox.Show("Vui lòng nhập Model");
                    return;
                }

                string connectionString = $"Data Source={serverName};Initial Catalog={databaseName};User ID={username};Password={password}";

                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    string query = @"SELECT Material_Name, Partnumber, Quantity FROM OOBA1.dbo.UpdateECN WHERE Sku_Name = @Model AND key_check = 'B'";

                    SqlCommand cmd = new SqlCommand(query, conn);
                    cmd.Parameters.AddWithValue("@Model", model);

                    SqlDataAdapter da = new SqlDataAdapter(cmd);
                    DataTable dt = new DataTable();
                    da.Fill(dt);

                    dataGridView1.DataSource = dt;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }

        private void LoadData_CheckBox2()
        {
            try
            {
                string model = txtModel.Text.Trim();

                if (string.IsNullOrEmpty(model))
                {
                    MessageBox.Show("Vui lòng nhập Model");
                    return;
                }

                string connectionString = $"Data Source={serverName};Initial Catalog={databaseName};User ID={username};Password={password}";

                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    string query = @"SELECT Material_Name, Partnumber, Quantity FROM OOBA1.dbo.UpdateECN WHERE Sku_Name = @Model AND key_check = 'K'";

                    SqlCommand cmd = new SqlCommand(query, conn);
                    cmd.Parameters.AddWithValue("@Model", model);

                    SqlDataAdapter da = new SqlDataAdapter(cmd);
                    DataTable dt = new DataTable();
                    da.Fill(dt);

                    dataGridView1.DataSource = dt;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }
        private void LoadData_CheckBox3()
        {
            try
            {
                string model = txtModel.Text.Trim();

                if (string.IsNullOrWhiteSpace(model))
                {
                    MessageBox.Show("Vui lòng nhập Model");
                    txtModel.Focus();
                    return;
                }

                string connectionString = $"Data Source={serverName};Initial Catalog={databaseName};User ID={username};Password={password}";

                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    string query = @"SELECT Material_Name, Partnumber, Quantity FROM OOBA1.dbo.UpdateECN WHERE Sku_Name = @Model";

                    using (SqlCommand cmd = new SqlCommand(query, conn))
                    {
                        cmd.Parameters.Add("@Model", SqlDbType.NVarChar).Value = model;

                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            DataTable dt = new DataTable();
                            da.Fill(dt);

                            dataGridView1.DataSource = dt;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }
        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (!checkBox1.Checked) return;

            checkBox2.Checked = false;
            checkBox3.Checked = false;

            LoadData_CheckBox1();
        }

        private void checkBox2_CheckedChanged(object sender, EventArgs e)
        {
            if (!checkBox2.Checked) return;

            checkBox1.Checked = false;
            checkBox3.Checked = false;

            LoadData_CheckBox2();
        }

        private void checkBox3_CheckedChanged(object sender, EventArgs e)
        {
            if (!checkBox3.Checked) return;

            checkBox1.Checked = false;
            checkBox2.Checked = false;

            LoadData_CheckBox3();
        }
        private void UpdateData_FromECN_Final()
        {
            try
            {
                string moInput = txtMo.Text.Trim();

                if (string.IsNullOrWhiteSpace(moInput))
                {
                    MessageBox.Show("Vui lòng nhập MO");
                    return;
                }

                string folderPath = @"E:\ECN\";
                var file = new DirectoryInfo(folderPath).GetFiles("*.xlsx").FirstOrDefault(f => f.Name.Contains("ECN"));
                if (file == null)
                {
                    MessageBox.Show("Không tìm thấy file ECN");
                    return;
                }

                string filePath = file.FullName;

                //ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

                FileInfo fileInfo = new FileInfo(filePath);

                string connectionString = $"Data Source={serverName};Initial Catalog={databaseName};User ID={username};Password={password}";

                int totalUpdate = 0;
                int totalReplace = 0;

                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    using (ExcelPackage package = new ExcelPackage(fileInfo))
                    {
                        ExcelWorksheet ws = package.Workbook.Worksheets[0];
                        int rowCount = ws.Dimension.Rows;

                        for (int i = 2; i <= rowCount; i++)
                        {
                            string moCell = ws.Cells[i, 2].Text.Trim();

                            if (!moCell.StartsWith(moInput)) continue;

                            string model = ws.Cells[i, 1].Text.Trim();
                            string changeType = ws.Cells[i, 4].Text.Trim();

                            if (!changeType.ToLower().Contains("replace")) continue;

                            totalReplace++;

                            string partBefore = ws.Cells[i, 5].Text.Trim();
                            string qtyBeforeStr = ws.Cells[i, 6].Text.Trim();
                            string partAfter = ws.Cells[i, 7].Text.Trim();
                            string qtyAfterStr = ws.Cells[i, 8].Text.Trim();

                            int qtyBefore = 0;
                            int qtyAfter = 0;

                            int.TryParse(qtyBeforeStr.Trim(), out qtyBefore);
                            int.TryParse(qtyAfterStr.Trim(), out qtyAfter);

                            // ❗ Nếu giống nhau hoàn toàn → bỏ qua
                            if (partBefore == partAfter && qtyBefore == qtyAfter)
                                continue;

                            // 🔥 Check tồn tại
                            string checkQuery = @"SELECT COUNT(*) FROM OOBA1.dbo.UpdateECN  WHERE Sku_Name = @Model  AND Partnumber = @PartBefore AND quantity = @QtyBefore";

                            SqlCommand checkCmd = new SqlCommand(checkQuery, conn);
                            checkCmd.Parameters.Add("@Model", SqlDbType.NVarChar).Value = model;
                            checkCmd.Parameters.Add("@PartBefore", SqlDbType.NVarChar).Value = partBefore;
                            checkCmd.Parameters.Add("@QtyBefore", SqlDbType.Int).Value = qtyBefore;

                            int count = (int)checkCmd.ExecuteScalar();

                            if (count == 0)
                                continue;

                            // 🔥 UPDATE
                            string updateQuery = @"UPDATE OOBA1.dbo.UpdateECN SET Partnumber = @PartAfter, quantity = @QtyAfter WHERE Sku_Name = @Model AND Partnumber = @PartBefore AND quantity = @QtyBefore";

                            SqlCommand updateCmd = new SqlCommand(updateQuery, conn);
                            updateCmd.Parameters.Add("@Model", SqlDbType.NVarChar).Value = model;
                            updateCmd.Parameters.Add("@PartBefore", SqlDbType.NVarChar).Value = partBefore;
                            updateCmd.Parameters.Add("@QtyBefore", SqlDbType.Int).Value = qtyBefore;
                            updateCmd.Parameters.Add("@PartAfter", SqlDbType.NVarChar).Value = partAfter;
                            updateCmd.Parameters.Add("@QtyAfter", SqlDbType.Int).Value = qtyAfter;

                            int rows = updateCmd.ExecuteNonQuery();
                            totalUpdate += rows;
                        }
                    }
                }

                if (totalReplace == 0)
                {
                    MessageBox.Show("Không có dữ liệu cần cập nhật cho MO");
                }
                else if (totalUpdate == 0)
                {
                    MessageBox.Show("Dữ liệu đã cập nhật mới nhất");
                }
                else
                {
                    MessageBox.Show($"Đã cập nhật {totalUpdate} dòng dữ liệu thành công");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }
        private void txtMo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateData_FromECN_Final();
            }
        }

        private void txtModel_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                LoadData_CheckBox3();
            }
            
        }
    }
}
