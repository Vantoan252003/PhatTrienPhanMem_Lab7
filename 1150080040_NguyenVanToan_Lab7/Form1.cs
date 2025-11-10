using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;

namespace _1150080040_NguyenVanToan_Lab7
{
    public partial class Form1 : Form
    {
        // Chuỗi kết nối - Bạn thay đổi theo database của mình
        string strCon = @"Data Source=(LocalDB)\MSSQLLocalDB;AttachDbFilename=C:\Users\VanToan123\source\repos\1150080040_NguyenVanToan_Lab7\1150080040_NguyenVanToan_Lab7\QuanLySach.mdf;Integrated Security=True";

        // Đối tượng kết nối
        SqlConnection sqlCon = null;
        SqlDataAdapter adapter = null;
        DataSet ds = null;

        // Controls
        private Label lblTitle;
        private Label lblMaXB;
        private Label lblTenNXB;
        private Label lblDiaChi;
        private TextBox txtMaXB;
        private TextBox txtTenNXB;
        private TextBox txtDiaChi;
        private Button btnThemDL;
        private Button btnLamMoi;
        private Button btnCapNhat;
        private Button btnXoa;
        private DataGridView dgvDanhSach;

        public Form1()
        {
            TaoGiaoDien();
            this.Load += Form1_Load;
            this.FormClosing += Form1_FormClosing;
        }

        private void TaoGiaoDien()
        {
            // Thiết lập Form
            this.Text = "Quản lý Nhà Xuất Bản";
            this.Size = new Size(800, 550);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.FixedSingle;
            this.MaximizeBox = false;

            // Label Title
            lblTitle = new Label();
            lblTitle.Text = "QUẢN LÝ NHÀ XUẤT BẢN";
            lblTitle.Font = new Font("Arial", 18, FontStyle.Bold);
            lblTitle.ForeColor = Color.DarkBlue;
            lblTitle.Location = new Point(230, 15);
            lblTitle.AutoSize = true;
            this.Controls.Add(lblTitle);

            // Label Mã XB
            lblMaXB = new Label();
            lblMaXB.Text = "Mã XB:";
            lblMaXB.Location = new Point(30, 70);
            lblMaXB.Size = new Size(80, 20);
            lblMaXB.Font = new Font("Arial", 10);
            this.Controls.Add(lblMaXB);

            // TextBox Mã XB
            txtMaXB = new TextBox();
            txtMaXB.Location = new Point(120, 68);
            txtMaXB.Size = new Size(200, 25);
            txtMaXB.Font = new Font("Arial", 10);
            this.Controls.Add(txtMaXB);

            // Label Tên NXB
            lblTenNXB = new Label();
            lblTenNXB.Text = "Tên NXB:";
            lblTenNXB.Location = new Point(30, 110);
            lblTenNXB.Size = new Size(80, 20);
            lblTenNXB.Font = new Font("Arial", 10);
            this.Controls.Add(lblTenNXB);

            // TextBox Tên NXB
            txtTenNXB = new TextBox();
            txtTenNXB.Location = new Point(120, 108);
            txtTenNXB.Size = new Size(200, 25);
            txtTenNXB.Font = new Font("Arial", 10);
            this.Controls.Add(txtTenNXB);

            // Label Địa chỉ
            lblDiaChi = new Label();
            lblDiaChi.Text = "Địa chỉ:";
            lblDiaChi.Location = new Point(30, 150);
            lblDiaChi.Size = new Size(80, 20);
            lblDiaChi.Font = new Font("Arial", 10);
            this.Controls.Add(lblDiaChi);

            // TextBox Địa chỉ
            txtDiaChi = new TextBox();
            txtDiaChi.Location = new Point(120, 148);
            txtDiaChi.Size = new Size(200, 25);
            txtDiaChi.Font = new Font("Arial", 10);
            this.Controls.Add(txtDiaChi);

            // Button Thêm dữ liệu
            btnThemDL = new Button();
            btnThemDL.Text = "Thêm dữ liệu";
            btnThemDL.Location = new Point(400, 68);
            btnThemDL.Size = new Size(130, 35);
            btnThemDL.Font = new Font("Arial", 10, FontStyle.Bold);
            btnThemDL.BackColor = Color.LightGreen;
            btnThemDL.FlatStyle = FlatStyle.Flat;
            btnThemDL.Cursor = Cursors.Hand;
            btnThemDL.Click += btnThemDL_Click;
            this.Controls.Add(btnThemDL);

            // Button Làm mới
            btnLamMoi = new Button();
            btnLamMoi.Text = "Làm mới";
            btnLamMoi.Location = new Point(400, 118);
            btnLamMoi.Size = new Size(130, 35);
            btnLamMoi.Font = new Font("Arial", 10, FontStyle.Bold);
            btnLamMoi.BackColor = Color.LightBlue;
            btnLamMoi.FlatStyle = FlatStyle.Flat;
            btnLamMoi.Cursor = Cursors.Hand;
            btnLamMoi.Click += btnLamMoi_Click;
            this.Controls.Add(btnLamMoi);

            // Button Cập nhật
            btnCapNhat = new Button();
            btnCapNhat.Text = "Cập nhật";
            btnCapNhat.Location = new Point(550, 68);
            btnCapNhat.Size = new Size(130, 35);
            btnCapNhat.Font = new Font("Arial", 10, FontStyle.Bold);
            btnCapNhat.BackColor = Color.Orange;
            btnCapNhat.FlatStyle = FlatStyle.Flat;
            btnCapNhat.Cursor = Cursors.Hand;
            btnCapNhat.Click += btnCapNhat_Click;
            this.Controls.Add(btnCapNhat);

            // Button Xóa
            btnXoa = new Button();
            btnXoa.Text = "Xóa";
            btnXoa.Location = new Point(550, 118);
            btnXoa.Size = new Size(130, 35);
            btnXoa.Font = new Font("Arial", 10, FontStyle.Bold);
            btnXoa.BackColor = Color.LightCoral;
            btnXoa.FlatStyle = FlatStyle.Flat;
            btnXoa.Cursor = Cursors.Hand;
            btnXoa.Click += btnXoa_Click;
            this.Controls.Add(btnXoa);

            // DataGridView
            dgvDanhSach = new DataGridView();
            dgvDanhSach.Location = new Point(30, 200);
            dgvDanhSach.Size = new Size(730, 300);
            dgvDanhSach.AllowUserToAddRows = false;
            dgvDanhSach.AllowUserToDeleteRows = false;
            dgvDanhSach.ReadOnly = true;
            dgvDanhSach.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvDanhSach.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgvDanhSach.BackgroundColor = Color.White;
            dgvDanhSach.Font = new Font("Arial", 9);
            dgvDanhSach.CellClick += dgvDanhSach_CellClick;
            this.Controls.Add(dgvDanhSach);
        }

        int vt = -1;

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

        // Hàm đóng kết nối
        private void DongKetNoi()
        {
            if (sqlCon != null && sqlCon.State == ConnectionState.Open)
            {
                sqlCon.Close();
            }
        }

        // Hàm xóa dữ liệu của các control
        private void XoaDuLieuForm()
        {
            txtMaXB.Text = txtTenNXB.Text = txtDiaChi.Text = "";
        }

        // Hàm hiển thị dữ liệu trên DataGridView
        private void HienThiDuLieu()
        {
            try
            {
                MoKetNoi();
                string query = "SELECT * FROM NhaXuatBan";
                adapter = new SqlDataAdapter(query, sqlCon);
                SqlCommandBuilder builder = new SqlCommandBuilder(adapter);
                ds = new DataSet();
                adapter.Fill(ds, "tblNhaXuatBan");
                dgvDanhSach.DataSource = ds.Tables["tblNhaXuatBan"];
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi kết nối database: " + ex.Message +
                    "\n\nVui lòng kiểm tra:\n" +
                    "1. Connection string có đúng không\n" +
                    "2. File .mdf có tồn tại không\n" +
                    "3. Bảng NhaXuatBan đã được tạo chưa",
                    "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // Sự kiện Load Form
        private void Form1_Load(object sender, EventArgs e)
        {
            HienThiDuLieu();
            XoaDuLieuForm();
        }

        // Nút Thêm dữ liệu
        private void btnThemDL_Click(object sender, EventArgs e)
        {
            try
            {
                // Kiểm tra dữ liệu đầu vào
                if (string.IsNullOrWhiteSpace(txtMaXB.Text) ||
                    string.IsNullOrWhiteSpace(txtTenNXB.Text))
                {
                    MessageBox.Show("Vui lòng nhập đầy đủ Mã XB và Tên NXB!",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                DataRow row = ds.Tables["tblNhaXuatBan"].NewRow();
                row["MaXB"] = txtMaXB.Text.Trim();
                row["TenNXB"] = txtTenNXB.Text.Trim();
                row["DiaChi"] = txtDiaChi.Text.Trim();

                ds.Tables["tblNhaXuatBan"].Rows.Add(row);

                int kq = adapter.Update(ds.Tables["tblNhaXuatBan"]);
                if (kq > 0)
                {
                    MessageBox.Show("Thêm dữ liệu thành công!",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    HienThiDuLieu();
                    XoaDuLieuForm();
                }
                else
                {
                    MessageBox.Show("Thêm dữ liệu không thành công!",
                        "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message,
                    "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // Nút Làm mới
        private void btnLamMoi_Click(object sender, EventArgs e)
        {
            XoaDuLieuForm();
            txtMaXB.Focus();
            vt = -1;
        }

        private void dgvDanhSach_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            vt = e.RowIndex;
            if (vt == -1) return;

            DataRow row = ds.Tables["tblNhaXuatBan"].Rows[vt];
            txtMaXB.Text = row["MaXB"].ToString().Trim();
            txtTenNXB.Text = row["TenNXB"].ToString().Trim();
            txtDiaChi.Text = row["DiaChi"].ToString().Trim();
        }

        private void btnCapNhat_Click(object sender, EventArgs e)
        {
            if (vt == -1)
            {
                MessageBox.Show("Bạn chưa chọn dữ liệu để chỉnh sửa!",
                    "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                if (string.IsNullOrWhiteSpace(txtMaXB.Text) ||
                    string.IsNullOrWhiteSpace(txtTenNXB.Text))
                {
                    MessageBox.Show("Vui lòng nhập đầy đủ Mã XB và Tên NXB!",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                DataRow row = ds.Tables["tblNhaXuatBan"].Rows[vt];
                row.BeginEdit();
                row["MaXB"] = txtMaXB.Text.Trim();
                row["TenNXB"] = txtTenNXB.Text.Trim();
                row["DiaChi"] = txtDiaChi.Text.Trim();
                row.EndEdit();

                int kq = adapter.Update(ds.Tables["tblNhaXuatBan"]);
                if (kq > 0)
                {
                    MessageBox.Show("Chỉnh sửa dữ liệu thành công!",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    HienThiDuLieu();
                    XoaDuLieuForm();
                    vt = -1;
                }
                else
                {
                    MessageBox.Show("Chỉnh sửa dữ liệu không thành công!",
                        "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message,
                    "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            if (vt == -1)
            {
                MessageBox.Show("Bạn chưa chọn dữ liệu để xóa!",
                    "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DialogResult result = MessageBox.Show("Bạn có thực sự muốn xóa hay không?",
                "Cảnh báo", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

            if (result == DialogResult.Yes)
            {
                XoaDuLieu();
                HienThiDuLieu();
                XoaDuLieuForm();
                vt = -1;
            }
        }

        private void XoaDuLieu()
        {
            try
            {
                DataRow row = ds.Tables["tblNhaXuatBan"].Rows[vt];
                row.Delete();

                int kq = adapter.Update(ds.Tables["tblNhaXuatBan"]);
                if (kq > 0)
                {
                    MessageBox.Show("Xóa dữ liệu thành công!",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show("Xóa dữ liệu không thành công!",
                        "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message +
                    "\n\nCó thể do dữ liệu này đang được sử dụng ở bảng khác (khóa ngoại).",
                    "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void Form1_FormClosing(object sender, FormClosingEventArgs e)
        {
            DongKetNoi();
        }
    }
}