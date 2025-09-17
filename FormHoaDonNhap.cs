using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace baidaynay
{
    public partial class FormHoaDonNhap : Form
    {
        SqlConnection conn;
        SqlDataAdapter da;
        DataTable dt;
        SqlCommand cmd;
        string connectionString = @"Data Source=.;Initial Catalog=QuanLyHT;Integrated Security=True";

        public FormHoaDonNhap()
        {
            InitializeComponent();
        }

        private void FormHoaDonNhap_Load(object sender, EventArgs e)
        {
            conn = new SqlConnection(connectionString);
            LoadComboBoxData(); 

 
            DataGridViewHoaDonNhap.CellClick += DataGridViewHoaDonNhap_CellClick;
        }

        private void LoadComboBoxData()
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();

                    
                    string sqlNV = "SELECT MaNV FROM NhanVien ORDER BY MaNV";
                    SqlDataAdapter daNV = new SqlDataAdapter(sqlNV, conn);
                    DataTable dtNV = new DataTable();
                    daNV.Fill(dtNV);
                    cboNhanVien.DataSource = dtNV;
                   // cboNhaCungCap.DisplayMember = "MaNV";
                    cboNhanVien.ValueMember = "MaNV";

                    
                    string sqlNCC = "SELECT MaNCC, TenNCC FROM NhaCungCap ORDER BY TenNCC";
                    SqlDataAdapter daNCC = new SqlDataAdapter(sqlNCC, conn);
                    DataTable dtNCC = new DataTable();
                    daNCC.Fill(dtNCC);
                    cboNhaCungCap.DataSource = dtNCC;
                    cboNhaCungCap.DisplayMember = "TenNCC";
                    cboNhaCungCap.ValueMember = "MaNCC";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi load ComboBox: " + ex.Message);
            }
        }


        private void LoadData()
        {
            try
            {
                conn.Open();
                string sql = "SELECT * FROM HoaDonNhap";
                da = new SqlDataAdapter(sql, conn);
                dt = new DataTable();
                da.Fill(dt);
                DataGridViewHoaDonNhap.DataSource = dt;
                conn.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi load dữ liệu: " + ex.Message);
            }
        }


        private void bttThem_Click(object sender, EventArgs e)
        {
            try
            {
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();
                    string query = "INSERT INTO HoaDonNhap (NgayNhap, MaNV, MaNCC, TongTien, GhiChu) " +
                                   "VALUES (@NgayNhap, @MaNV, @MaNCC, @TongTien, @GhiChu)";
                    SqlCommand command = new SqlCommand(query, connection);
                    command.Parameters.AddWithValue("@NgayNhap", dateTimePickerNgayNhap.Value);
                    command.Parameters.AddWithValue("@MaNV", cboNhanVien.SelectedValue);
                    command.Parameters.AddWithValue("@MaNCC", cboNhaCungCap.SelectedValue);
                    command.Parameters.AddWithValue("@TongTien", decimal.Parse(txtTongTien.Text));
                    command.Parameters.AddWithValue("@GhiChu", txtGhiChu.Text);

                    command.ExecuteNonQuery();
                    MessageBox.Show("Thêm mới thành công!");
                    LoadData();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi thêm mới: " + ex.Message);
            }
        }


        private void bttSua_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtMaHDN.Text))
            {
                MessageBox.Show("Vui lòng chọn hóa đơn nhập cần sửa!");
                return;
            }

            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    string query = "UPDATE HoaDonNhap " +
                                   "SET NgayNhap = @NgayNhap, MaNV = @MaNV, MaNCC = @MaNCC, TongTien = @TongTien, GhiChu = @GhiChu " +
                                   "WHERE MaHDN = @MaHDN";

                    SqlCommand cmd = new SqlCommand(query, conn);
                    cmd.Parameters.AddWithValue("@MaHDN", int.Parse(txtMaHDN.Text));
                    cmd.Parameters.AddWithValue("@NgayNhap", dateTimePickerNgayNhap.Value);
                    cmd.Parameters.AddWithValue("@MaNV", cboNhanVien.SelectedValue);
                    cmd.Parameters.AddWithValue("@MaNCC", cboNhaCungCap.SelectedValue);
                    cmd.Parameters.AddWithValue("@TongTien", decimal.Parse(txtTongTien.Text));
                    cmd.Parameters.AddWithValue("@GhiChu", txtGhiChu.Text);

                    int rows = cmd.ExecuteNonQuery();
                    if (rows > 0)
                    {
                        MessageBox.Show("Cập nhật thành công!");
                        LoadData();
                    }
                    else
                    {
                        MessageBox.Show("Không tìm thấy hóa đơn để cập nhật!");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi cập nhật: " + ex.Message);
            }
        }


        private void bttXoa_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtMaHDN.Text))
            {
                MessageBox.Show("Vui lòng chọn hóa đơn cần xóa!");
                return;
            }

            if (MessageBox.Show("Bạn có chắc chắn muốn xóa?", "Xác nhận", MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                try
                {
                    using (SqlConnection connection = new SqlConnection(connectionString))
                    {
                        connection.Open();
                        string query = "DELETE FROM HoaDonNhap WHERE MaHDN = @MaHDN";
                        SqlCommand command = new SqlCommand(query, connection);
                        command.Parameters.AddWithValue("@MaHDN", int.Parse(txtMaHDN.Text));

                        command.ExecuteNonQuery();
                        MessageBox.Show("Xóa thành công!");
                        LoadData();
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi khi xóa: " + ex.Message);
                }
            }
        }


        private void bttReset_Click(object sender, EventArgs e)
        {
            txtMaHDN.Clear();
            txtTongTien.Clear();
            txtGhiChu.Clear();
            cboNhanVien.SelectedIndex = -1;
            cboNhaCungCap.SelectedIndex = -1;
            dateTimePickerNgayNhap.Value = DateTime.Now;
        }


        private void bttLuu_Click(object sender, EventArgs e)
        {
            try
            {
                SqlCommandBuilder builder = new SqlCommandBuilder(da);
                da.Update(dt);
                MessageBox.Show("Lưu dữ liệu thành công!");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi lưu dữ liệu: " + ex.Message);
            }
        }


        private void DataGridViewHoaDonNhap_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = DataGridViewHoaDonNhap.Rows[e.RowIndex];

                txtMaHDN.Text = row.Cells["MaHDN"].Value.ToString();
                dateTimePickerNgayNhap.Value = Convert.ToDateTime(row.Cells["NgayNhap"].Value);

                if (row.Cells["MaNV"].Value != null && row.Cells["MaNV"].Value != DBNull.Value)
                    cboNhanVien.SelectedValue = Convert.ToInt32(row.Cells["MaNV"].Value);

                if (row.Cells["MaNCC"].Value != null && row.Cells["MaNCC"].Value != DBNull.Value)
                    cboNhaCungCap.SelectedValue = Convert.ToInt32(row.Cells["MaNCC"].Value);

                txtTongTien.Text = row.Cells["TongTien"].Value.ToString();
                txtGhiChu.Text = row.Cells["GhiChu"].Value.ToString();
            }
        }
    }
}

