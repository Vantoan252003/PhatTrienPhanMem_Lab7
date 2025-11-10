using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;

namespace _1150080040_NguyenVanToan_Lab7_Phan4
{
    public partial class Form1 : Form
    {
        // Chuỗi kết nối - Thay đổi theo máy của bạn
        string strCon = @"Data Source=(LocalDB)\MSSQLLocalDB;AttachDbFilename=C:\Users\VanToan123\source\repos\1150080040_NguyenVanToan_Lab7_Phan4\1150080040_NguyenVanToan_Lab7_Phan4\QLBanHang.mdf;Integrated Security=True";

        // Đối tượng kết nối
        SqlConnection sqlCon = null;
        SqlDataAdapter adapter = null;
        DataSet ds = null;

        // Controls
        private TabControl tabControl;

        // Tab Mặt hàng
        private TabPage tabMatHang;
        private Label lblTitleMH, lblMaSP, lblTenSP, lblNgaySX, lblNgayHH, lblDonVi, lblDonGia, lblGhiChu;
        private TextBox txtMaSP, txtTenSP, txtDonVi, txtDonGia, txtGhiChu;
        private DateTimePicker dtpNgaySX, dtpNgayHH;
        private Button btnThemMH, btnSuaMH, btnXoaMH, btnLamMoiMH;
        private DataGridView dgvMatHang;

        // Tab Nhà cung cấp
        private TabPage tabNhaCC;
        private Label lblTitleNCC, lblMaNCC, lblTenNCC, lblDiaChi, lblMaSoThue, lblTaiKhoan, lblDienThoai;
        private TextBox txtMaNCC, txtTenNCC, txtDiaChi, txtMaSoThue, txtTaiKhoan, txtDienThoai;
        private Button btnThemNCC, btnSuaNCC, btnXoaNCC, btnLamMoiNCC;
        private DataGridView dgvNhaCC;

        // Tab Hàng nhập
        private TabPage tabHangNhap;
        private Label lblTitleHN, lblMaSPHN, lblMaNCCHN, lblSoLuong, lblDonGiaHN, lblSoHD, lblNgayGH;
        private ComboBox cboMaSP, cboMaNCC;
        private TextBox txtSoLuong, txtDonGiaHN, txtSoHD;
        private DateTimePicker dtpNgayGH;
        private Button btnThemHN, btnSuaHN, btnXoaHN, btnLamMoiHN;
        private DataGridView dgvHangNhap;

        // Biến lưu vị trí dòng được chọn
        int vtMH = -1, vtNCC = -1, vtHN = -1;

        public Form1()
        {
            TaoGiaoDien();
            this.Load += Form1_Load;
            this.FormClosing += Form1_FormClosing;
        }

        private void TaoGiaoDien()
        {
            // Thiết lập Form
            this.Text = "Quản lý Bán Hàng";
            this.Size = new Size(1000, 650);
            this.StartPosition = FormStartPosition.CenterScreen;

            // TabControl
            tabControl = new TabControl();
            tabControl.Location = new Point(10, 10);
            tabControl.Size = new Size(970, 600);
            this.Controls.Add(tabControl);

            // Tạo 3 tab
            TaoTabMatHang();
            TaoTabNhaCC();
            TaoTabHangNhap();
        }

        #region Tab Mặt Hàng
        private void TaoTabMatHang()
        {
            tabMatHang = new TabPage("Quản lý Mặt hàng");
            tabControl.TabPages.Add(tabMatHang);

            // Title
            lblTitleMH = new Label();
            lblTitleMH.Text = "QUẢN LÝ MẶT HÀNG";
            lblTitleMH.Font = new Font("Arial", 16, FontStyle.Bold);
            lblTitleMH.ForeColor = Color.DarkBlue;
            lblTitleMH.Location = new Point(350, 10);
            lblTitleMH.AutoSize = true;
            tabMatHang.Controls.Add(lblTitleMH);

            // Labels và TextBoxes
            int startY = 50;
            lblMaSP = new Label { Text = "Mã SP:", Location = new Point(20, startY), Size = new Size(80, 20) };
            txtMaSP = new TextBox { Location = new Point(110, startY - 2), Size = new Size(150, 25) };

            lblTenSP = new Label { Text = "Tên SP:", Location = new Point(20, startY + 35), Size = new Size(80, 20) };
            txtTenSP = new TextBox { Location = new Point(110, startY + 33), Size = new Size(150, 25) };

            lblNgaySX = new Label { Text = "Ngày SX:", Location = new Point(20, startY + 70), Size = new Size(80, 20) };
            dtpNgaySX = new DateTimePicker { Location = new Point(110, startY + 68), Size = new Size(150, 25), Format = DateTimePickerFormat.Short };

            lblNgayHH = new Label { Text = "Ngày HH:", Location = new Point(20, startY + 105), Size = new Size(80, 20) };
            dtpNgayHH = new DateTimePicker { Location = new Point(110, startY + 103), Size = new Size(150, 25), Format = DateTimePickerFormat.Short };

            lblDonVi = new Label { Text = "Đơn vị:", Location = new Point(300, startY), Size = new Size(80, 20) };
            txtDonVi = new TextBox { Location = new Point(390, startY - 2), Size = new Size(150, 25) };

            lblDonGia = new Label { Text = "Đơn giá:", Location = new Point(300, startY + 35), Size = new Size(80, 20) };
            txtDonGia = new TextBox { Location = new Point(390, startY + 33), Size = new Size(150, 25) };

            lblGhiChu = new Label { Text = "Ghi chú:", Location = new Point(300, startY + 70), Size = new Size(80, 20) };
            txtGhiChu = new TextBox { Location = new Point(390, startY + 68), Size = new Size(150, 60), Multiline = true };

            tabMatHang.Controls.AddRange(new Control[] { lblMaSP, txtMaSP, lblTenSP, txtTenSP, lblNgaySX, dtpNgaySX,
                lblNgayHH, dtpNgayHH, lblDonVi, txtDonVi, lblDonGia, txtDonGia, lblGhiChu, txtGhiChu });

            // Buttons
            btnThemMH = new Button { Text = "Thêm", Location = new Point(600, startY), Size = new Size(100, 30), BackColor = Color.LightGreen };
            btnThemMH.Click += btnThemMH_Click;

            btnSuaMH = new Button { Text = "Sửa", Location = new Point(710, startY), Size = new Size(100, 30), BackColor = Color.Orange };
            btnSuaMH.Click += btnSuaMH_Click;

            btnXoaMH = new Button { Text = "Xóa", Location = new Point(820, startY), Size = new Size(100, 30), BackColor = Color.LightCoral };
            btnXoaMH.Click += btnXoaMH_Click;

            btnLamMoiMH = new Button { Text = "Làm mới", Location = new Point(600, startY + 40), Size = new Size(100, 30), BackColor = Color.LightBlue };
            btnLamMoiMH.Click += btnLamMoiMH_Click;

            tabMatHang.Controls.AddRange(new Control[] { btnThemMH, btnSuaMH, btnXoaMH, btnLamMoiMH });

            // DataGridView
            dgvMatHang = new DataGridView();
            dgvMatHang.Location = new Point(20, 220);
            dgvMatHang.Size = new Size(920, 320);
            dgvMatHang.AllowUserToAddRows = false;
            dgvMatHang.ReadOnly = true;
            dgvMatHang.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvMatHang.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgvMatHang.BackgroundColor = Color.White;
            dgvMatHang.CellClick += dgvMatHang_CellClick;
            tabMatHang.Controls.Add(dgvMatHang);
        }
        #endregion

        #region Tab Nhà Cung Cấp
        private void TaoTabNhaCC()
        {
            tabNhaCC = new TabPage("Quản lý Nhà cung cấp");
            tabControl.TabPages.Add(tabNhaCC);

            // Title
            lblTitleNCC = new Label();
            lblTitleNCC.Text = "QUẢN LÝ NHÀ CUNG CẤP";
            lblTitleNCC.Font = new Font("Arial", 16, FontStyle.Bold);
            lblTitleNCC.ForeColor = Color.DarkBlue;
            lblTitleNCC.Location = new Point(320, 10);
            lblTitleNCC.AutoSize = true;
            tabNhaCC.Controls.Add(lblTitleNCC);

            int startY = 50;
            lblMaNCC = new Label { Text = "Mã NCC:", Location = new Point(20, startY), Size = new Size(80, 20) };
            txtMaNCC = new TextBox { Location = new Point(110, startY - 2), Size = new Size(150, 25) };

            lblTenNCC = new Label { Text = "Tên NCC:", Location = new Point(20, startY + 35), Size = new Size(80, 20) };
            txtTenNCC = new TextBox { Location = new Point(110, startY + 33), Size = new Size(150, 25) };

            lblDiaChi = new Label { Text = "Địa chỉ:", Location = new Point(20, startY + 70), Size = new Size(80, 20) };
            txtDiaChi = new TextBox { Location = new Point(110, startY + 68), Size = new Size(150, 60), Multiline = true };

            lblMaSoThue = new Label { Text = "Mã số thuế:", Location = new Point(300, startY), Size = new Size(80, 20) };
            txtMaSoThue = new TextBox { Location = new Point(390, startY - 2), Size = new Size(150, 25) };

            lblTaiKhoan = new Label { Text = "Tài khoản:", Location = new Point(300, startY + 35), Size = new Size(80, 20) };
            txtTaiKhoan = new TextBox { Location = new Point(390, startY + 33), Size = new Size(150, 25) };

            lblDienThoai = new Label { Text = "Điện thoại:", Location = new Point(300, startY + 70), Size = new Size(80, 20) };
            txtDienThoai = new TextBox { Location = new Point(390, startY + 68), Size = new Size(150, 25) };

            tabNhaCC.Controls.AddRange(new Control[] { lblMaNCC, txtMaNCC, lblTenNCC, txtTenNCC, lblDiaChi, txtDiaChi,
                lblMaSoThue, txtMaSoThue, lblTaiKhoan, txtTaiKhoan, lblDienThoai, txtDienThoai });

            // Buttons
            btnThemNCC = new Button { Text = "Thêm", Location = new Point(600, startY), Size = new Size(100, 30), BackColor = Color.LightGreen };
            btnThemNCC.Click += btnThemNCC_Click;

            btnSuaNCC = new Button { Text = "Sửa", Location = new Point(710, startY), Size = new Size(100, 30), BackColor = Color.Orange };
            btnSuaNCC.Click += btnSuaNCC_Click;

            btnXoaNCC = new Button { Text = "Xóa", Location = new Point(820, startY), Size = new Size(100, 30), BackColor = Color.LightCoral };
            btnXoaNCC.Click += btnXoaNCC_Click;

            btnLamMoiNCC = new Button { Text = "Làm mới", Location = new Point(600, startY + 40), Size = new Size(100, 30), BackColor = Color.LightBlue };
            btnLamMoiNCC.Click += btnLamMoiNCC_Click;

            tabNhaCC.Controls.AddRange(new Control[] { btnThemNCC, btnSuaNCC, btnXoaNCC, btnLamMoiNCC });

            // DataGridView
            dgvNhaCC = new DataGridView();
            dgvNhaCC.Location = new Point(20, 220);
            dgvNhaCC.Size = new Size(920, 320);
            dgvNhaCC.AllowUserToAddRows = false;
            dgvNhaCC.ReadOnly = true;
            dgvNhaCC.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvNhaCC.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgvNhaCC.BackgroundColor = Color.White;
            dgvNhaCC.CellClick += dgvNhaCC_CellClick;
            tabNhaCC.Controls.Add(dgvNhaCC);
        }
        #endregion

        #region Tab Hàng Nhập
        private void TaoTabHangNhap()
        {
            tabHangNhap = new TabPage("Quản lý Hàng nhập");
            tabControl.TabPages.Add(tabHangNhap);

            // Title
            lblTitleHN = new Label();
            lblTitleHN.Text = "QUẢN LÝ HÀNG NHẬP";
            lblTitleHN.Font = new Font("Arial", 16, FontStyle.Bold);
            lblTitleHN.ForeColor = Color.DarkBlue;
            lblTitleHN.Location = new Point(350, 10);
            lblTitleHN.AutoSize = true;
            tabHangNhap.Controls.Add(lblTitleHN);

            int startY = 50;
            lblMaSPHN = new Label { Text = "Mã SP:", Location = new Point(20, startY), Size = new Size(80, 20) };
            cboMaSP = new ComboBox { Location = new Point(110, startY - 2), Size = new Size(150, 25), DropDownStyle = ComboBoxStyle.DropDownList };

            lblMaNCCHN = new Label { Text = "Mã NCC:", Location = new Point(20, startY + 35), Size = new Size(80, 20) };
            cboMaNCC = new ComboBox { Location = new Point(110, startY + 33), Size = new Size(150, 25), DropDownStyle = ComboBoxStyle.DropDownList };

            lblSoLuong = new Label { Text = "Số lượng:", Location = new Point(20, startY + 70), Size = new Size(80, 20) };
            txtSoLuong = new TextBox { Location = new Point(110, startY + 68), Size = new Size(150, 25) };

            lblDonGiaHN = new Label { Text = "Đơn giá:", Location = new Point(300, startY), Size = new Size(80, 20) };
            txtDonGiaHN = new TextBox { Location = new Point(390, startY - 2), Size = new Size(150, 25) };

            lblSoHD = new Label { Text = "Số HĐ:", Location = new Point(300, startY + 35), Size = new Size(80, 20) };
            txtSoHD = new TextBox { Location = new Point(390, startY + 33), Size = new Size(150, 25) };

            lblNgayGH = new Label { Text = "Ngày GH:", Location = new Point(300, startY + 70), Size = new Size(80, 20) };
            dtpNgayGH = new DateTimePicker { Location = new Point(390, startY + 68), Size = new Size(150, 25), Format = DateTimePickerFormat.Short };

            tabHangNhap.Controls.AddRange(new Control[] { lblMaSPHN, cboMaSP, lblMaNCCHN, cboMaNCC, lblSoLuong, txtSoLuong,
                lblDonGiaHN, txtDonGiaHN, lblSoHD, txtSoHD, lblNgayGH, dtpNgayGH });

            // Buttons
            btnThemHN = new Button { Text = "Thêm", Location = new Point(600, startY), Size = new Size(100, 30), BackColor = Color.LightGreen };
            btnThemHN.Click += btnThemHN_Click;

            btnSuaHN = new Button { Text = "Sửa", Location = new Point(710, startY), Size = new Size(100, 30), BackColor = Color.Orange };
            btnSuaHN.Click += btnSuaHN_Click;

            btnXoaHN = new Button { Text = "Xóa", Location = new Point(820, startY), Size = new Size(100, 30), BackColor = Color.LightCoral };
            btnXoaHN.Click += btnXoaHN_Click;

            btnLamMoiHN = new Button { Text = "Làm mới", Location = new Point(600, startY + 40), Size = new Size(100, 30), BackColor = Color.LightBlue };
            btnLamMoiHN.Click += btnLamMoiHN_Click;

            tabHangNhap.Controls.AddRange(new Control[] { btnThemHN, btnSuaHN, btnXoaHN, btnLamMoiHN });

            // DataGridView
            dgvHangNhap = new DataGridView();
            dgvHangNhap.Location = new Point(20, 220);
            dgvHangNhap.Size = new Size(920, 320);
            dgvHangNhap.AllowUserToAddRows = false;
            dgvHangNhap.ReadOnly = true;
            dgvHangNhap.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvHangNhap.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgvHangNhap.BackgroundColor = Color.White;
            dgvHangNhap.CellClick += dgvHangNhap_CellClick;
            tabHangNhap.Controls.Add(dgvHangNhap);
        }
        #endregion

        #region Kết nối CSDL
        private void MoKetNoi()
        {
            if (sqlCon == null)
            {
                sqlCon = new SqlConnection(strCon);
            }
            if (sqlCon.State == ConnectionState.Closed)
            {
                sqlCon.Open();
            }
        }

        private void DongKetNoi()
        {
            if (sqlCon != null && sqlCon.State == ConnectionState.Open)
            {
                sqlCon.Close();
            }
        }
        #endregion

        #region Load Form
        private void Form1_Load(object sender, EventArgs e)
        {
            try
            {
                HienThiMatHang();
                HienThiNhaCC();
                HienThiHangNhap();
                LoadComboBox();
                XoaDuLieuFormMH();
                XoaDuLieuFormNCC();
                XoaDuLieuFormHN();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi kết nối: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        #endregion

        #region Mặt Hàng
        private void HienThiMatHang()
        {
            try
            {
                MoKetNoi();
                string query = "SELECT * FROM tblMatHang";
                adapter = new SqlDataAdapter(query, sqlCon);
                SqlCommandBuilder builder = new SqlCommandBuilder(adapter);
                ds = new DataSet();
                adapter.Fill(ds, "tblMatHang");
                dgvMatHang.DataSource = ds.Tables["tblMatHang"];
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void XoaDuLieuFormMH()
        {
            txtMaSP.Clear();
            txtTenSP.Clear();
            txtDonVi.Clear();
            txtDonGia.Clear();
            txtGhiChu.Clear();
            dtpNgaySX.Value = DateTime.Now;
            dtpNgayHH.Value = DateTime.Now;
            vtMH = -1;
        }

        private void dgvMatHang_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            vtMH = e.RowIndex;
            if (vtMH == -1) return;

            DataRow row = ds.Tables["tblMatHang"].Rows[vtMH];
            txtMaSP.Text = row["MaSP"].ToString().Trim();
            txtTenSP.Text = row["TenSP"].ToString().Trim();
            dtpNgaySX.Value = Convert.ToDateTime(row["NgaySX"]);
            dtpNgayHH.Value = Convert.ToDateTime(row["NgayHH"]);
            txtDonVi.Text = row["DonVi"].ToString().Trim();
            txtDonGia.Text = row["DonGia"].ToString().Trim();
            txtGhiChu.Text = row["GhiChu"].ToString().Trim();
        }

        private void btnThemMH_Click(object sender, EventArgs e)
        {
            try
            {
                MoKetNoi();
                SqlCommand cmd = new SqlCommand("sp_InsertMatHang", sqlCon);
                cmd.CommandType = CommandType.StoredProcedure;
                cmd.Parameters.AddWithValue("@MaSP", txtMaSP.Text.Trim());
                cmd.Parameters.AddWithValue("@TenSP", txtTenSP.Text.Trim());
                cmd.Parameters.AddWithValue("@NgaySX", dtpNgaySX.Value);
                cmd.Parameters.AddWithValue("@NgayHH", dtpNgayHH.Value);
                cmd.Parameters.AddWithValue("@DonVi", txtDonVi.Text.Trim());
                cmd.Parameters.AddWithValue("@DonGia", txtDonGia.Text.Trim());
                cmd.Parameters.AddWithValue("@GhiChu", txtGhiChu.Text.Trim());

                cmd.ExecuteNonQuery();
                MessageBox.Show("Thêm thành công!");
                HienThiMatHang();
                LoadComboBox();
                XoaDuLieuFormMH();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }


        private void btnSuaMH_Click(object sender, EventArgs e)
        {
            try
            {
                MoKetNoi();
                SqlCommand cmd = new SqlCommand("sp_UpdateMatHang", sqlCon);
                cmd.CommandType = CommandType.StoredProcedure;
                cmd.Parameters.AddWithValue("@MaSP", txtMaSP.Text.Trim());
                cmd.Parameters.AddWithValue("@TenSP", txtTenSP.Text.Trim());
                cmd.Parameters.AddWithValue("@NgaySX", dtpNgaySX.Value);
                cmd.Parameters.AddWithValue("@NgayHH", dtpNgayHH.Value);
                cmd.Parameters.AddWithValue("@DonVi", txtDonVi.Text.Trim());
                cmd.Parameters.AddWithValue("@DonGia", txtDonGia.Text.Trim());
                cmd.Parameters.AddWithValue("@GhiChu", txtGhiChu.Text.Trim());

                cmd.ExecuteNonQuery();
                MessageBox.Show("Cập nhật thành công!");
                HienThiMatHang();
                XoaDuLieuFormMH();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }


        private void btnXoaMH_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Xóa mặt hàng này?", "Xác nhận", MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                try
                {
                    MoKetNoi();
                    SqlCommand cmd = new SqlCommand("sp_DeleteMatHang", sqlCon);
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.Parameters.AddWithValue("@MaSP", txtMaSP.Text.Trim());
                    cmd.ExecuteNonQuery();

                    MessageBox.Show("Xóa thành công!");
                    HienThiMatHang();
                    LoadComboBox();
                    XoaDuLieuFormMH();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi: " + ex.Message);
                }
            }
        }


        private void btnLamMoiMH_Click(object sender, EventArgs e)
        {
            XoaDuLieuFormMH();
        }
        #endregion

        #region Nhà Cung Cấp
        private void HienThiNhaCC()
        {
            try
            {
                MoKetNoi();
                string query = "SELECT * FROM tblNhaCC";
                SqlDataAdapter adapterNCC = new SqlDataAdapter(query, sqlCon);
                SqlCommandBuilder builder = new SqlCommandBuilder(adapterNCC);
                DataSet dsNCC = new DataSet();
                adapterNCC.Fill(dsNCC, "tblNhaCC");
                dgvNhaCC.DataSource = dsNCC.Tables["tblNhaCC"];
                dgvNhaCC.Tag = new object[] { adapterNCC, dsNCC };
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void XoaDuLieuFormNCC()
        {
            txtMaNCC.Clear();
            txtTenNCC.Clear();
            txtDiaChi.Clear();
            txtMaSoThue.Clear();
            txtTaiKhoan.Clear();
            txtDienThoai.Clear();
            vtNCC = -1;
        }

        private void dgvNhaCC_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            vtNCC = e.RowIndex;
            if (vtNCC == -1) return;

            object[] tag = (object[])dgvNhaCC.Tag;
            DataSet dsNCC = (DataSet)tag[1];
            DataRow row = dsNCC.Tables["tblNhaCC"].Rows[vtNCC];

            txtMaNCC.Text = row["MaNhaCC"].ToString().Trim();
            txtTenNCC.Text = row["TenNhaCC"].ToString().Trim();
            txtDiaChi.Text = row["DiaChi"].ToString().Trim();
            txtMaSoThue.Text = row["MaSoThue"].ToString().Trim();
            txtTaiKhoan.Text = row["TaiKhoan"].ToString().Trim();
            txtDienThoai.Text = row["DienThoai"].ToString().Trim();
        }

        private void btnThemNCC_Click(object sender, EventArgs e)
        {
            try
            {
                MoKetNoi();
                SqlCommand cmd = new SqlCommand("sp_InsertNhaCC", sqlCon);
                cmd.CommandType = CommandType.StoredProcedure;
                cmd.Parameters.AddWithValue("@MaNhaCC", txtMaNCC.Text.Trim());
                cmd.Parameters.AddWithValue("@TenNhaCC", txtTenNCC.Text.Trim());
                cmd.Parameters.AddWithValue("@DiaChi", txtDiaChi.Text.Trim());
                cmd.Parameters.AddWithValue("@MaSoThue", txtMaSoThue.Text.Trim());
                cmd.Parameters.AddWithValue("@TaiKhoan", txtTaiKhoan.Text.Trim());
                cmd.Parameters.AddWithValue("@DienThoai", txtDienThoai.Text.Trim());
                cmd.ExecuteNonQuery();

                MessageBox.Show("Thêm thành công!");
                HienThiNhaCC();
                LoadComboBox();
                XoaDuLieuFormNCC();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }


        private void btnSuaNCC_Click(object sender, EventArgs e)
        {
            try
            {
                MoKetNoi();
                SqlCommand cmd = new SqlCommand("sp_UpdateNhaCC", sqlCon);
                cmd.CommandType = CommandType.StoredProcedure;
                cmd.Parameters.AddWithValue("@MaNhaCC", txtMaNCC.Text.Trim());
                cmd.Parameters.AddWithValue("@TenNhaCC", txtTenNCC.Text.Trim());
                cmd.Parameters.AddWithValue("@DiaChi", txtDiaChi.Text.Trim());
                cmd.Parameters.AddWithValue("@MaSoThue", txtMaSoThue.Text.Trim());
                cmd.Parameters.AddWithValue("@TaiKhoan", txtTaiKhoan.Text.Trim());
                cmd.Parameters.AddWithValue("@DienThoai", txtDienThoai.Text.Trim());
                cmd.ExecuteNonQuery();

                MessageBox.Show("Cập nhật thành công!");
                HienThiNhaCC();
                XoaDuLieuFormNCC();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }


        private void btnXoaNCC_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Xóa nhà cung cấp này?", "Xác nhận", MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                try
                {
                    MoKetNoi();
                    SqlCommand cmd = new SqlCommand("sp_DeleteNhaCC", sqlCon);
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.Parameters.AddWithValue("@MaNhaCC", txtMaNCC.Text.Trim());
                    cmd.ExecuteNonQuery();

                    MessageBox.Show("Xóa thành công!");
                    HienThiNhaCC();
                    LoadComboBox();
                    XoaDuLieuFormNCC();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi: " + ex.Message);
                }
            }
        }


        private void btnLamMoiNCC_Click(object sender, EventArgs e)
        {
            XoaDuLieuFormNCC();
        }
        #endregion

        #region Hàng Nhập
        private void LoadComboBox()
        {
            try
            {
                MoKetNoi();

                // Load ComboBox Mã SP
                string sqlSP = "SELECT MaSP FROM tblMatHang";
                SqlDataAdapter daSP = new SqlDataAdapter(sqlSP, sqlCon);
                DataTable dtSP = new DataTable();
                daSP.Fill(dtSP);
                cboMaSP.DataSource = dtSP;
                cboMaSP.DisplayMember = "MaSP";
                cboMaSP.ValueMember = "MaSP";

                // Load ComboBox Mã NCC
                string sqlNCC = "SELECT MaNhaCC FROM tblNhaCC";
                SqlDataAdapter daNCC = new SqlDataAdapter(sqlNCC, sqlCon);
                DataTable dtNCC = new DataTable();
                daNCC.Fill(dtNCC);
                cboMaNCC.DataSource = dtNCC;
                cboMaNCC.DisplayMember = "MaNhaCC";
                cboMaNCC.ValueMember = "MaNhaCC";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi load combobox: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void HienThiHangNhap()
        {
            try
            {
                MoKetNoi();
                string query = "SELECT * FROM tblHangNhap";
                SqlDataAdapter adapterHN = new SqlDataAdapter(query, sqlCon);
                SqlCommandBuilder builder = new SqlCommandBuilder(adapterHN);
                DataSet dsHN = new DataSet();
                adapterHN.Fill(dsHN, "tblHangNhap");
                dgvHangNhap.DataSource = dsHN.Tables["tblHangNhap"];
                dgvHangNhap.Tag = new object[] { adapterHN, dsHN };
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void XoaDuLieuFormHN()
        {
            if (cboMaSP.Items.Count > 0) cboMaSP.SelectedIndex = 0;
            if (cboMaNCC.Items.Count > 0) cboMaNCC.SelectedIndex = 0;
            txtSoLuong.Clear();
            txtDonGiaHN.Clear();
            txtSoHD.Clear();
            dtpNgayGH.Value = DateTime.Now;
            vtHN = -1;
        }

        private void dgvHangNhap_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            vtHN = e.RowIndex;
            if (vtHN == -1) return;

            object[] tag = (object[])dgvHangNhap.Tag;
            DataSet dsHN = (DataSet)tag[1];
            DataRow row = dsHN.Tables["tblHangNhap"].Rows[vtHN];

            cboMaSP.Text = row["MaSP"].ToString().Trim();
            cboMaNCC.Text = row["MaNhaCC"].ToString().Trim();
            txtSoLuong.Text = row["SoLuong"].ToString().Trim();
            txtDonGiaHN.Text = row["DonGia"].ToString().Trim();
            txtSoHD.Text = row["SoHD"].ToString().Trim();
            dtpNgayGH.Value = Convert.ToDateTime(row["NgayGH"]);
        }

        private void btnThemHN_Click(object sender, EventArgs e)
        {
            try
            {
                MoKetNoi();
                SqlCommand cmd = new SqlCommand("sp_InsertHangNhap", sqlCon);
                cmd.CommandType = CommandType.StoredProcedure;

                cmd.Parameters.AddWithValue("@MaSP", cboMaSP.SelectedValue);
                cmd.Parameters.AddWithValue("@MaNhaCC", cboMaNCC.SelectedValue);
                cmd.Parameters.AddWithValue("@SoLuong", txtSoLuong.Text);
                cmd.Parameters.AddWithValue("@DonGia", txtDonGiaHN.Text);
                cmd.Parameters.AddWithValue("@SoHD", txtSoHD.Text.Trim());
                cmd.Parameters.AddWithValue("@NgayGH", dtpNgayGH.Value);

                cmd.ExecuteNonQuery();
                MessageBox.Show("Thêm thành công!");
                HienThiHangNhap();
                XoaDuLieuFormHN();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }


        private void btnSuaHN_Click(object sender, EventArgs e)
        {
            try
            {
                MoKetNoi();
                SqlCommand cmd = new SqlCommand("sp_UpdateHangNhap", sqlCon);
                cmd.CommandType = CommandType.StoredProcedure;

                cmd.Parameters.AddWithValue("@MaSP", cboMaSP.SelectedValue);
                cmd.Parameters.AddWithValue("@MaNhaCC", cboMaNCC.SelectedValue);
                cmd.Parameters.AddWithValue("@SoLuong", txtSoLuong.Text);
                cmd.Parameters.AddWithValue("@DonGia", txtDonGiaHN.Text);
                cmd.Parameters.AddWithValue("@SoHD", txtSoHD.Text.Trim());
                cmd.Parameters.AddWithValue("@NgayGH", dtpNgayGH.Value);

                cmd.ExecuteNonQuery();
                MessageBox.Show("Cập nhật thành công!");
                HienThiHangNhap();
                XoaDuLieuFormHN();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message);
            }
        }


        private void btnXoaHN_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Xóa dữ liệu này?", "Xác nhận", MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                try
                {
                    MoKetNoi();
                    SqlCommand cmd = new SqlCommand("sp_DeleteHangNhap", sqlCon);
                    cmd.CommandType = CommandType.StoredProcedure;

                    cmd.Parameters.AddWithValue("@SoHD", txtSoHD.Text.Trim());

                    cmd.ExecuteNonQuery();
                    MessageBox.Show("Xóa thành công!");
                    HienThiHangNhap();
                    XoaDuLieuFormHN();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi: " + ex.Message);
                }
            }
        }

        private void btnLamMoiHN_Click(object sender, EventArgs e)
        {
            XoaDuLieuFormHN();
        }
        #endregion

        private void Form1_FormClosing(object sender, FormClosingEventArgs e)
        {
            DongKetNoi();
        }
    }
}