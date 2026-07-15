' ============================================================
' FormQuanLyNhanVien.vb  -  dat trong thu muc Forms
' Quan ly nhan vien (them/sua/xoa + doi mat khau). Phan quyen QL_NHANVIEN.
' ============================================================

Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Public Class FormQuanLyNhanVien
    Inherits Form

    Private ReadOnly dgv As New DataGridView()
    Private ReadOnly txtHoTen As New TextBox()
    Private ReadOnly txtTenDN As New TextBox()
    Private ReadOnly txtMatKhau As New TextBox()
    Private ReadOnly cboVaiTro As New ComboBox()
    Private ReadOnly chkHoatDong As New CheckBox()
    Private ReadOnly btnThem As New Button()
    Private ReadOnly btnCapNhat As New Button()
    Private ReadOnly btnXoa As New Button()
    Private ReadOnly btnLamMoi As New Button()

    Private _maNVChon As Integer = 0
    Private ReadOnly _coQuyen As Boolean = PhienLamViec.CoQuyen("QL_NHANVIEN")

    Public Sub New()
        Me.Text = "Quan ly nhan vien"
        Me.ClientSize = New Size(840, 560)
        Me.StartPosition = FormStartPosition.CenterParent

        dgv.Dock = DockStyle.Fill
        dgv.ReadOnly = True
        dgv.AllowUserToAddRows = False
        dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dgv.MultiSelect = False
        dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        AddHandler dgv.SelectionChanged, AddressOf dgv_SelectionChanged

        Dim panel As New TableLayoutPanel With {
            .Dock = DockStyle.Bottom, .Height = 210, .ColumnCount = 4, .Padding = New Padding(10)
        }
        panel.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 100))
        panel.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))
        panel.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 100))
        panel.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))

        panel.Controls.Add(TaoNhan("Ho ten:"), 0, 0)
        txtHoTen.Dock = DockStyle.Fill
        panel.Controls.Add(txtHoTen, 1, 0)
        panel.Controls.Add(TaoNhan("Vai tro:"), 2, 0)
        cboVaiTro.Dock = DockStyle.Fill
        cboVaiTro.DropDownStyle = ComboBoxStyle.DropDownList
        panel.Controls.Add(cboVaiTro, 3, 0)

        panel.Controls.Add(TaoNhan("Ten dang nhap:"), 0, 1)
        txtTenDN.Dock = DockStyle.Fill
        panel.Controls.Add(txtTenDN, 1, 1)
        chkHoatDong.Text = "Dang hoat dong"
        chkHoatDong.Checked = True
        chkHoatDong.Dock = DockStyle.Fill
        panel.Controls.Add(chkHoatDong, 3, 1)

        panel.Controls.Add(TaoNhan("Mat khau:"), 0, 2)
        txtMatKhau.Dock = DockStyle.Fill
        txtMatKhau.PasswordChar = "*"c
        panel.Controls.Add(txtMatKhau, 1, 2)
        panel.Controls.Add(New Label With {
            .Text = "(Khi sua: de trong = giu mat khau cu)",
            .Dock = DockStyle.Fill, .ForeColor = Color.Gray, .TextAlign = ContentAlignment.MiddleLeft}, 2, 2)
        panel.SetColumnSpan(panel.GetControlFromPosition(2, 2), 2)

        Dim flow As New FlowLayoutPanel With {.Dock = DockStyle.Fill}
        btnThem.Text = "Them"
        btnCapNhat.Text = "Cap nhat"
        btnXoa.Text = "Xoa"
        btnLamMoi.Text = "Lam moi"
        AddHandler btnThem.Click, AddressOf btnThem_Click
        AddHandler btnCapNhat.Click, AddressOf btnCapNhat_Click
        AddHandler btnXoa.Click, AddressOf btnXoa_Click
        AddHandler btnLamMoi.Click, AddressOf btnLamMoi_Click
        For Each b In New Button() {btnThem, btnCapNhat, btnXoa, btnLamMoi}
            b.Size = New Size(95, 34)
            flow.Controls.Add(b)
        Next
        panel.Controls.Add(flow, 0, 3)
        panel.SetColumnSpan(flow, 4)

        Me.Controls.Add(dgv)
        Me.Controls.Add(panel)

        If Not _coQuyen Then
            txtHoTen.Enabled = False
            txtTenDN.Enabled = False
            txtMatKhau.Enabled = False
            cboVaiTro.Enabled = False
            chkHoatDong.Enabled = False
            btnThem.Enabled = False
            btnCapNhat.Enabled = False
            btnXoa.Enabled = False
        End If

        NapVaiTro()
        NapDanhSach()
        XoaForm()
    End Sub

    Private Function TaoNhan(text As String) As Label
        Return New Label With {.Text = text, .TextAlign = ContentAlignment.MiddleLeft, .Dock = DockStyle.Fill}
    End Function

    Private Sub NapVaiTro()
        Dim dt = NhanVienDAL.LayVaiTro()
        cboVaiTro.DataSource = dt
        cboVaiTro.DisplayMember = "TenVaiTro"
        cboVaiTro.ValueMember = "MaVaiTro"
        cboVaiTro.SelectedIndex = -1
    End Sub

    Private Sub NapDanhSach()
        dgv.DataSource = NhanVienDAL.LayDanhSach()
        If dgv.Columns.Contains("MaVaiTro") Then dgv.Columns("MaVaiTro").Visible = False
        If dgv.Columns.Contains("MaNV") Then dgv.Columns("MaNV").HeaderText = "Ma"
        If dgv.Columns.Contains("HoTen") Then dgv.Columns("HoTen").HeaderText = "Ho ten"
        If dgv.Columns.Contains("TenDangNhap") Then dgv.Columns("TenDangNhap").HeaderText = "Ten DN"
        If dgv.Columns.Contains("TenVaiTro") Then dgv.Columns("TenVaiTro").HeaderText = "Vai tro"
        If dgv.Columns.Contains("DangHoatDong") Then dgv.Columns("DangHoatDong").HeaderText = "Hoat dong"
    End Sub

    Private Sub dgv_SelectionChanged(sender As Object, e As EventArgs)
        If dgv.CurrentRow Is Nothing OrElse dgv.CurrentRow.DataBoundItem Is Nothing Then Return
        Dim r = CType(dgv.CurrentRow.DataBoundItem, DataRowView).Row
        _maNVChon = Convert.ToInt32(r("MaNV"))
        txtHoTen.Text = r("HoTen").ToString()
        txtTenDN.Text = r("TenDangNhap").ToString()
        cboVaiTro.SelectedValue = Convert.ToInt32(r("MaVaiTro"))
        chkHoatDong.Checked = Convert.ToBoolean(r("DangHoatDong"))
        txtMatKhau.Clear()   ' khong bao gio do mat khau len
    End Sub

    Private Sub XoaForm()
        _maNVChon = 0
        txtHoTen.Clear()
        txtTenDN.Clear()
        txtMatKhau.Clear()
        cboVaiTro.SelectedIndex = -1
        chkHoatDong.Checked = True
    End Sub

    Private Function HopLe(themMoi As Boolean) As Boolean
        If String.IsNullOrWhiteSpace(txtHoTen.Text) Then
            MessageBox.Show("Nhap ho ten.") : Return False
        End If
        If String.IsNullOrWhiteSpace(txtTenDN.Text) Then
            MessageBox.Show("Nhap ten dang nhap.") : Return False
        End If
        If cboVaiTro.SelectedIndex < 0 Then
            MessageBox.Show("Chon vai tro.") : Return False
        End If
        If themMoi AndAlso String.IsNullOrWhiteSpace(txtMatKhau.Text) Then
            MessageBox.Show("Nhap mat khau cho nhan vien moi.") : Return False
        End If
        Return True
    End Function

    Private Sub btnThem_Click(sender As Object, e As EventArgs)
        If Not HopLe(True) Then Return
        Try
            NhanVienDAL.ThemNhanVien(txtHoTen.Text.Trim(), CInt(cboVaiTro.SelectedValue),
                                     txtTenDN.Text.Trim(), txtMatKhau.Text, chkHoatDong.Checked)
            NapDanhSach()
            XoaForm()
            MessageBox.Show("Da them nhan vien.")
        Catch ex As Exception
            MessageBox.Show("Loi (co the trung ten dang nhap): " & ex.Message)
        End Try
    End Sub

    Private Sub btnCapNhat_Click(sender As Object, e As EventArgs)
        If _maNVChon = 0 Then MessageBox.Show("Chon mot nhan vien.") : Return
        If Not HopLe(False) Then Return
        Try
            NhanVienDAL.SuaNhanVien(_maNVChon, txtHoTen.Text.Trim(), CInt(cboVaiTro.SelectedValue),
                                    txtTenDN.Text.Trim(), chkHoatDong.Checked)
            ' Neu co nhap mat khau moi thi doi luon
            If Not String.IsNullOrWhiteSpace(txtMatKhau.Text) Then
                NhanVienDAL.DoiMatKhau(_maNVChon, txtMatKhau.Text)
            End If
            NapDanhSach()
            XoaForm()
            MessageBox.Show("Da cap nhat.")
        Catch ex As Exception
            MessageBox.Show("Loi (co the trung ten dang nhap): " & ex.Message)
        End Try
    End Sub

    Private Sub btnXoa_Click(sender As Object, e As EventArgs)
        If _maNVChon = 0 Then MessageBox.Show("Chon mot nhan vien.") : Return
        If _maNVChon = PhienLamViec.NguoiDung.MaNV Then
            MessageBox.Show("Khong the xoa chinh tai khoan dang dang nhap.") : Return
        End If
        If MessageBox.Show("Xoa nhan vien nay?", "Xac nhan", MessageBoxButtons.YesNo) <> DialogResult.Yes Then Return
        Try
            NhanVienDAL.XoaNhanVien(_maNVChon)
            NapDanhSach()
            XoaForm()
        Catch ex As Exception
            MessageBox.Show("Khong xoa duoc (nhan vien da co hoa don/nhat ky)." & vbCrLf &
                            "Nen bo tick 'Dang hoat dong' thay vi xoa." & vbCrLf & ex.Message)
        End Try
    End Sub

    Private Sub btnLamMoi_Click(sender As Object, e As EventArgs)
        NapDanhSach()
        XoaForm()
    End Sub

End Class
