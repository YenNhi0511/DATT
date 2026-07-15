' ============================================================
' FormCauHinh.vb  -  dat trong thu muc Forms
' Sua cau hinh quan (thong tin + thue + phi + co tinh nang). Phan quyen CAU_HINH.
' ============================================================

Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Public Class FormCauHinh
    Inherits Form

    Private ReadOnly txtTenQuan As New TextBox()
    Private ReadOnly txtDiaChi As New TextBox()
    Private ReadOnly txtDienThoai As New TextBox()
    Private ReadOnly txtMaSoThue As New TextBox()
    Private ReadOnly cboLoaiHinh As New ComboBox()
    Private ReadOnly txtThue As New TextBox()
    Private ReadOnly txtPhi As New TextBox()
    Private ReadOnly chkBan As New CheckBox()
    Private ReadOnly chkTuyChon As New CheckBox()
    Private ReadOnly btnLuu As New Button()

    Private _maCH As Integer = 0
    Private ReadOnly _coQuyen As Boolean = PhienLamViec.CoQuyen("CAU_HINH")

    Public Sub New()
        Me.Text = "Cau hinh quan"
        Me.ClientSize = New Size(480, 440)
        Me.StartPosition = FormStartPosition.CenterParent
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.MaximizeBox = False

        Dim layout As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 2, .Padding = New Padding(15)}
        layout.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 165))
        layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))

        Dim r As Integer = 0
        ThemHang(layout, r, "Ten quan:", txtTenQuan) : r += 1
        ThemHang(layout, r, "Dia chi:", txtDiaChi) : r += 1
        ThemHang(layout, r, "Dien thoai:", txtDienThoai) : r += 1
        ThemHang(layout, r, "Ma so thue:", txtMaSoThue) : r += 1

        cboLoaiHinh.DropDownStyle = ComboBoxStyle.DropDown
        cboLoaiHinh.Items.AddRange(New Object() {"NhaHang", "Cafe", "TiemNuoc", "QuanAn"})
        ThemHang(layout, r, "Loai hinh:", cboLoaiHinh) : r += 1
        ThemHang(layout, r, "Thue suat mac dinh (%):", txtThue) : r += 1
        ThemHang(layout, r, "Phi phuc vu (%):", txtPhi) : r += 1

        chkBan.Text = "Su dung so do ban"
        chkBan.Dock = DockStyle.Fill
        layout.Controls.Add(chkBan, 1, r) : r += 1
        chkTuyChon.Text = "Su dung tuy chon mon (topping)"
        chkTuyChon.Dock = DockStyle.Fill
        layout.Controls.Add(chkTuyChon, 1, r) : r += 1

        btnLuu.Text = "Luu cau hinh"
        btnLuu.Dock = DockStyle.Fill
        btnLuu.Height = 40
        AddHandler btnLuu.Click, AddressOf btnLuu_Click
        layout.Controls.Add(btnLuu, 0, r)
        layout.SetColumnSpan(btnLuu, 2)

        Me.Controls.Add(layout)

        If Not _coQuyen Then
            For Each c As Control In New Control() {txtTenQuan, txtDiaChi, txtDienThoai, txtMaSoThue,
                                                    cboLoaiHinh, txtThue, txtPhi, chkBan, chkTuyChon, btnLuu}
                c.Enabled = False
            Next
        End If

        Nap()
    End Sub

    Private Sub ThemHang(layout As TableLayoutPanel, r As Integer, nhan As String, ctrl As Control)
        layout.Controls.Add(New Label With {.Text = nhan, .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleLeft}, 0, r)
        ctrl.Dock = DockStyle.Fill
        layout.Controls.Add(ctrl, 1, r)
    End Sub

    Private Sub Nap()
        Dim r = CauHinhDAL.LayCauHinh()
        If r Is Nothing Then
            MessageBox.Show("Chua co dong cau hinh trong DB.") : Return
        End If
        _maCH = Convert.ToInt32(r("MaCH"))
        txtTenQuan.Text = ChuoiAnToan(r("TenQuan"))
        txtDiaChi.Text = ChuoiAnToan(r("DiaChi"))
        txtDienThoai.Text = ChuoiAnToan(r("DienThoai"))
        txtMaSoThue.Text = ChuoiAnToan(r("MaSoThue"))
        cboLoaiHinh.Text = ChuoiAnToan(r("LoaiHinhKinhDoanh"))
        txtThue.Text = Convert.ToDecimal(r("ThueSuatMacDinh")).ToString("0.##")
        txtPhi.Text = Convert.ToDecimal(r("PhanTramPhiPhucVu")).ToString("0.##")
        chkBan.Checked = Convert.ToBoolean(r("SuDungBan"))
        chkTuyChon.Checked = Convert.ToBoolean(r("SuDungTuyChonMon"))
    End Sub

    Private Function ChuoiAnToan(o As Object) As String
        If o Is Nothing OrElse IsDBNull(o) Then Return ""
        Return o.ToString()
    End Function

    Private Sub btnLuu_Click(sender As Object, e As EventArgs)
        If _maCH = 0 Then MessageBox.Show("Chua nap duoc cau hinh.") : Return
        If String.IsNullOrWhiteSpace(txtTenQuan.Text) Then MessageBox.Show("Nhap ten quan.") : Return

        Dim thue As Decimal, phi As Decimal
        If Not Decimal.TryParse(txtThue.Text, thue) OrElse thue < 0 OrElse thue > 100 Then
            MessageBox.Show("Thue suat phai tu 0 den 100.") : Return
        End If
        If Not Decimal.TryParse(txtPhi.Text, phi) OrElse phi < 0 OrElse phi > 100 Then
            MessageBox.Show("Phi phuc vu phai tu 0 den 100.") : Return
        End If

        Try
            CauHinhDAL.LuuCauHinh(_maCH, txtTenQuan.Text.Trim(), txtDiaChi.Text.Trim(),
                                  txtDienThoai.Text.Trim(), txtMaSoThue.Text.Trim(),
                                  If(String.IsNullOrWhiteSpace(cboLoaiHinh.Text), "NhaHang", cboLoaiHinh.Text.Trim()),
                                  thue, phi, chkBan.Checked, chkTuyChon.Checked)
            MessageBox.Show("Da luu cau hinh. Thue/phi moi se ap dung cho cac hoa don sau.")
        Catch ex As Exception
            MessageBox.Show("Loi: " & ex.Message)
        End Try
    End Sub

End Class
