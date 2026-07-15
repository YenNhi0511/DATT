' ============================================================
' FormThanhToan.vb  -  dat trong thu muc Forms
' Hop thoai thanh toan: cong thue theo muc + phi phuc vu + giam gia,
' chon hinh thuc, chot thanh toan va giai phong ban.
' ============================================================

Imports System.Data
Imports System.Diagnostics
Imports System.Drawing
Imports System.Text
Imports System.Windows.Forms

Public Class FormThanhToan
    Inherits Form

    Private ReadOnly _maHD As Integer
    Private ReadOnly _maBan As Integer
    Private _tienHang As Decimal = 0
    Private _tongThue As Decimal = 0
    Private _phiPhanTram As Decimal = 0

    Private ReadOnly lblThueChiTiet As New Label()
    Private ReadOnly lblTienHang As New Label()
    Private ReadOnly lblTongThue As New Label()
    Private ReadOnly chkPhi As New CheckBox()
    Private ReadOnly txtPhi As New TextBox()
    Private ReadOnly txtGiamGia As New TextBox()
    Private ReadOnly cboHinhThuc As New ComboBox()
    Private ReadOnly lblTong As New Label()
    Private ReadOnly btnThanhToan As New Button()
    Private ReadOnly btnHuy As New Button()

    Public Sub New(maHD As Integer, maBan As Integer)
        _maHD = maHD
        _maBan = maBan

        Me.Text = "Thanh toan hoa don"
        Me.ClientSize = New Size(450, 480)
        Me.StartPosition = FormStartPosition.CenterParent
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False

        ' --- Nap thue theo muc + tong tien hang/thue ---
        _phiPhanTram = ThanhToanBLL.LayPhanTramPhiPhucVu()
        Dim dtThue = ThanhToanBLL.LayThueTheoMuc(_maHD)
        Dim sb As New StringBuilder()
        For Each r As DataRow In dtThue.Rows
            Dim ts = Convert.ToDecimal(r("ThueSuat"))
            Dim hang = Convert.ToDecimal(r("TienHang"))
            Dim thue = Convert.ToDecimal(r("TienThue"))
            _tienHang += hang
            _tongThue += thue
            sb.AppendLine($"Thue {ts:0.##}% : hang {hang:#,##0}  ->  thue {thue:#,##0}")
        Next

        Dim layout As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 2, .RowCount = 9, .Padding = New Padding(15)}
        layout.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 150))
        layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
        layout.RowStyles.Add(New RowStyle(SizeType.Absolute, 90))
        layout.RowStyles.Add(New RowStyle(SizeType.Absolute, 28))
        layout.RowStyles.Add(New RowStyle(SizeType.Absolute, 28))
        layout.RowStyles.Add(New RowStyle(SizeType.Absolute, 28))
        layout.RowStyles.Add(New RowStyle(SizeType.Absolute, 30))
        layout.RowStyles.Add(New RowStyle(SizeType.Absolute, 30))
        layout.RowStyles.Add(New RowStyle(SizeType.Absolute, 30))
        layout.RowStyles.Add(New RowStyle(SizeType.Absolute, 44))
        layout.RowStyles.Add(New RowStyle(SizeType.Absolute, 52))

        ' Row 0: thue theo muc
        lblThueChiTiet.Text = If(sb.Length = 0, "(khong co mon)", sb.ToString())
        lblThueChiTiet.Dock = DockStyle.Fill
        layout.Controls.Add(TaoNhan("Thue theo muc:"), 0, 0)
        layout.Controls.Add(lblThueChiTiet, 1, 0)

        ' Row 1: tien hang
        lblTienHang.Text = _tienHang.ToString("#,##0")
        lblTienHang.Dock = DockStyle.Fill
        lblTienHang.TextAlign = ContentAlignment.MiddleLeft
        layout.Controls.Add(TaoNhan("Tien hang:"), 0, 1)
        layout.Controls.Add(lblTienHang, 1, 1)

        ' Row 2: tong thue
        lblTongThue.Text = _tongThue.ToString("#,##0")
        lblTongThue.Dock = DockStyle.Fill
        lblTongThue.TextAlign = ContentAlignment.MiddleLeft
        layout.Controls.Add(TaoNhan("Tong thue:"), 0, 2)
        layout.Controls.Add(lblTongThue, 1, 2)

        ' Row 3: checkbox phi phuc vu
        chkPhi.Text = $"Tinh phi phuc vu ({_phiPhanTram:0.##}%)"
        chkPhi.Checked = True
        chkPhi.Dock = DockStyle.Fill
        AddHandler chkPhi.CheckedChanged, Sub(s, e) PhiToggle()
        layout.Controls.Add(chkPhi, 0, 3)
        layout.SetColumnSpan(chkPhi, 2)

        ' Row 4: phi phuc vu (so tien, sua duoc)
        txtPhi.Dock = DockStyle.Fill
        txtPhi.Text = TinhPhiMacDinh().ToString("0")
        AddHandler txtPhi.TextChanged, Sub(s, e) CapNhatTong()
        layout.Controls.Add(TaoNhan("Phi phuc vu:"), 0, 4)
        layout.Controls.Add(txtPhi, 1, 4)

        ' Row 5: giam gia (chi sua duoc neu co quyen GIAM_GIA)
        txtGiamGia.Dock = DockStyle.Fill
        txtGiamGia.Text = "0"
        AddHandler txtGiamGia.TextChanged, Sub(s, e) CapNhatTong()
        If Not PhienLamViec.CoQuyen("GIAM_GIA") Then txtGiamGia.Enabled = False
        layout.Controls.Add(TaoNhan("Giam gia (tien):"), 0, 5)
        layout.Controls.Add(txtGiamGia, 1, 5)

        ' Row 6: hinh thuc thanh toan
        cboHinhThuc.Dock = DockStyle.Fill
        cboHinhThuc.DropDownStyle = ComboBoxStyle.DropDownList
        cboHinhThuc.Items.AddRange(New Object() {"Tien mat", "Chuyen khoan", "The"})
        cboHinhThuc.SelectedIndex = 0
        layout.Controls.Add(TaoNhan("Hinh thuc:"), 0, 6)
        layout.Controls.Add(cboHinhThuc, 1, 6)

        ' Row 7: tong thanh toan
        lblTong.Font = New Font("Segoe UI", 14, FontStyle.Bold)
        lblTong.ForeColor = Color.DarkGreen
        lblTong.Dock = DockStyle.Fill
        lblTong.TextAlign = ContentAlignment.MiddleLeft
        layout.Controls.Add(TaoNhan("TONG THANH TOAN:"), 0, 7)
        layout.Controls.Add(lblTong, 1, 7)

        ' Row 8: nut
        Dim flow As New FlowLayoutPanel With {.Dock = DockStyle.Fill, .FlowDirection = FlowDirection.RightToLeft}
        btnThanhToan.Text = "Thanh toan"
        btnThanhToan.Size = New Size(130, 40)
        AddHandler btnThanhToan.Click, AddressOf btnThanhToan_Click
        btnHuy.Text = "Huy"
        btnHuy.Size = New Size(90, 40)
        btnHuy.DialogResult = DialogResult.Cancel
        Me.CancelButton = btnHuy
        flow.Controls.Add(btnThanhToan)
        flow.Controls.Add(btnHuy)
        layout.Controls.Add(flow, 0, 8)
        layout.SetColumnSpan(flow, 2)

        Me.Controls.Add(layout)

        Theme.ApDungChung(Me)
        CapNhatTong()
    End Sub

    Private Function TaoNhan(text As String) As Label
        Return New Label With {
            .Text = text, .Dock = DockStyle.Fill, .TextAlign = ContentAlignment.MiddleLeft
        }
    End Function

    Private Function TinhPhiMacDinh() As Decimal
        Return ThanhToanBLL.PhiMacDinh(_tienHang, _phiPhanTram)
    End Function

    Private Function ParseDec(s As String) As Decimal
        Dim d As Decimal
        If Decimal.TryParse(s, d) AndAlso d >= 0 Then Return d
        Return 0
    End Function

    Private Function LayPhi() As Decimal
        If Not chkPhi.Checked Then Return 0
        Return ParseDec(txtPhi.Text)
    End Function

    Private Sub PhiToggle()
        If chkPhi.Checked Then
            txtPhi.Enabled = True
            txtPhi.Text = TinhPhiMacDinh().ToString("0")
        Else
            txtPhi.Enabled = False
            txtPhi.Text = "0"
        End If
        CapNhatTong()
    End Sub

    Private Sub CapNhatTong()
        Dim tong = ThanhToanBLL.TongThanhToan(_tienHang, LayPhi(), _tongThue, ParseDec(txtGiamGia.Text))
        lblTong.Text = tong.ToString("#,##0")
    End Sub

    Private Sub btnThanhToan_Click(sender As Object, e As EventArgs)
        Dim phi = LayPhi()
        Dim giam = ParseDec(txtGiamGia.Text)
        Dim tong = ThanhToanBLL.TongThanhToan(_tienHang, phi, _tongThue, giam)
        Try
            ThanhToanBLL.ThanhToan(_maHD, _maBan, _tienHang, phi, giam, _tongThue, tong,
                                 cboHinhThuc.SelectedItem.ToString())
            MessageBox.Show("Thanh toan thanh cong. Tong: " & tong.ToString("#,##0"))
            ' Hoi xuat phieu tinh tien
            If MessageBox.Show("Xuat phieu tinh tien ra Excel?", "In phieu",
                               MessageBoxButtons.YesNo) = DialogResult.Yes Then
                XuatPhieuRaExcel(_maHD)
            End If
            Me.DialogResult = DialogResult.OK
            Me.Close()
        Catch ex As Exception
            MessageBox.Show("Loi thanh toan: " & ex.Message)
        End Try
    End Sub

    ' Chon noi luu va xuat phieu tinh tien
    Private Sub XuatPhieuRaExcel(maHD As Integer)
        Using sfd As New SaveFileDialog()
            sfd.Filter = "Excel (*.xlsx)|*.xlsx"
            sfd.FileName = "PhieuTinhTien_HD" & maHD & ".xlsx"
            If sfd.ShowDialog() <> DialogResult.OK Then Return
            Try
                XuatHoaDon.XuatPhieuExcel(maHD, sfd.FileName)
                If MessageBox.Show("Da xuat phieu. Mo file ngay?", "Xong",
                                   MessageBoxButtons.YesNo) = DialogResult.Yes Then
                    Process.Start(New ProcessStartInfo(sfd.FileName) With {.UseShellExecute = True})
                End If
            Catch ex As Exception
                MessageBox.Show("Loi xuat phieu: " & ex.Message)
            End Try
        End Using
    End Sub

End Class
