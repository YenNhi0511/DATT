' ============================================================
' FormBanHang.vb  -  thu muc Forms  (UI HIEN DAI - Guna.UI2)
' Man hinh ban hang: 3 the (ban / thuc don / hoa don). Logic giu nguyen.
' Yeu cau NuGet: Guna.UI2.WinForms
' ============================================================

Imports System.Data
Imports System.Drawing
Imports System.Linq
Imports System.Windows.Forms
Imports Guna.UI2.WinForms

Public Class FormBanHang
    Inherits Form

    Private ReadOnly lstBan As New ListBox()
    Private ReadOnly lstMon As New ListBox()
    Private ReadOnly dgvCart As New Guna2DataGridView()
    Private ReadOnly lblBan As New Label()
    Private ReadOnly lblTamTinh As New Label()
    Private ReadOnly btnThemMon As New Guna2Button()
    Private ReadOnly btnTang As New Guna2Button()
    Private ReadOnly btnGiam As New Guna2Button()
    Private ReadOnly btnXoaMon As New Guna2Button()
    Private ReadOnly btnLuu As New Guna2Button()
    Private ReadOnly btnThanhToan As New Guna2Button()

    Private ReadOnly _cart As New List(Of DongHoaDon)
    Private _monTable As DataTable
    Private _maBanChon As Integer = 0
    Private _thueMacDinh As Decimal = 8
    Private _dangNapBan As Boolean = False
    Private ReadOnly _coQuyen As Boolean = PhienLamViec.CoQuyen("BAN_HANG")

    ' Mau
    Private Shared ReadOnly Xanh As Color = Color.FromArgb(33, 105, 180)
    Private Shared ReadOnly XanhDam As Color = Color.FromArgb(25, 85, 150)
    Private Shared ReadOnly Do_ As Color = Color.FromArgb(200, 70, 70)
    Private Shared ReadOnly DoDam As Color = Color.FromArgb(175, 55, 55)
    Private Shared ReadOnly Xanhla As Color = Color.FromArgb(40, 160, 90)
    Private Shared ReadOnly XanhlaDam As Color = Color.FromArgb(32, 135, 75)

    Public Sub New()
        Me.Text = "Ban hang"
        Me.ClientSize = New Size(1000, 600)
        Me.StartPosition = FormStartPosition.CenterParent

        _thueMacDinh = BanHangBLL.LayThueMacDinh()

        Dim root As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 3, .RowCount = 1, .Padding = New Padding(6)}
        root.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 24))
        root.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 32))
        root.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 44))
        root.RowStyles.Add(New RowStyle(SizeType.Percent, 100))

        ' ===== The 1: Ban =====
        Dim card1 = TaoCard()
        lstBan.Dock = DockStyle.Fill
        lstBan.BorderStyle = BorderStyle.None
        lstBan.Font = New Font("Segoe UI", 10.5F)
        lstBan.IntegralHeight = False
        AddHandler lstBan.SelectedIndexChanged, AddressOf lstBan_Changed
        card1.Controls.Add(lstBan)
        card1.Controls.Add(TaoTitle("BAN"))
        root.Controls.Add(card1, 0, 0)

        ' ===== The 2: Thuc don =====
        Dim card2 = TaoCard()
        lstMon.Dock = DockStyle.Fill
        lstMon.BorderStyle = BorderStyle.None
        lstMon.Font = New Font("Segoe UI", 10.5F)
        lstMon.IntegralHeight = False
        AddHandler lstMon.DoubleClick, AddressOf btnThemMon_Click
        StyleNut(btnThemMon, "Them mon  ->", Xanh, XanhDam)
        btnThemMon.Dock = DockStyle.Bottom
        btnThemMon.Height = 42
        AddHandler btnThemMon.Click, AddressOf btnThemMon_Click
        card2.Controls.Add(lstMon)
        card2.Controls.Add(btnThemMon)
        card2.Controls.Add(TaoTitle("THUC DON (nhap doi de them)"))
        root.Controls.Add(card2, 1, 0)

        ' ===== The 3: Hoa don =====
        Dim card3 = TaoCard()
        Dim inner As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 1, .RowCount = 5, .BackColor = Color.White}
        inner.RowStyles.Add(New RowStyle(SizeType.Absolute, 28))
        inner.RowStyles.Add(New RowStyle(SizeType.Percent, 100))
        inner.RowStyles.Add(New RowStyle(SizeType.Absolute, 44))
        inner.RowStyles.Add(New RowStyle(SizeType.Absolute, 34))
        inner.RowStyles.Add(New RowStyle(SizeType.Absolute, 50))

        lblBan.Text = "Chua chon ban"
        lblBan.Dock = DockStyle.Fill
        lblBan.Font = New Font("Segoe UI", 11, FontStyle.Bold)
        lblBan.ForeColor = Color.FromArgb(40, 45, 55)
        inner.Controls.Add(lblBan, 0, 0)

        dgvCart.Dock = DockStyle.Fill
        dgvCart.ReadOnly = True
        dgvCart.AllowUserToAddRows = False
        dgvCart.RowHeadersVisible = False
        dgvCart.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dgvCart.MultiSelect = False
        dgvCart.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        inner.Controls.Add(dgvCart, 0, 1)

        Dim flowBtn As New FlowLayoutPanel With {.Dock = DockStyle.Fill}
        StyleNut(btnTang, "+", Xanh, XanhDam) : btnTang.Size = New Size(46, 34)
        StyleNut(btnGiam, "-", Xanh, XanhDam) : btnGiam.Size = New Size(46, 34)
        StyleNut(btnXoaMon, "Xoa mon", Do_, DoDam) : btnXoaMon.Size = New Size(96, 34)
        AddHandler btnTang.Click, AddressOf btnTang_Click
        AddHandler btnGiam.Click, AddressOf btnGiam_Click
        AddHandler btnXoaMon.Click, AddressOf btnXoaMon_Click
        flowBtn.Controls.Add(btnTang)
        flowBtn.Controls.Add(btnGiam)
        flowBtn.Controls.Add(btnXoaMon)
        inner.Controls.Add(flowBtn, 0, 2)

        lblTamTinh.Text = "Tam tinh: 0"
        lblTamTinh.Dock = DockStyle.Fill
        lblTamTinh.Font = New Font("Segoe UI", 12, FontStyle.Bold)
        lblTamTinh.TextAlign = ContentAlignment.MiddleRight
        lblTamTinh.ForeColor = Xanh
        inner.Controls.Add(lblTamTinh, 0, 3)

        Dim pSave As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 2, .RowCount = 1, .BackColor = Color.White}
        pSave.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))
        pSave.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))
        StyleNut(btnLuu, "Luu hoa don", Xanh, XanhDam)
        btnLuu.Dock = DockStyle.Fill
        btnLuu.Margin = New Padding(0, 4, 4, 4)
        StyleNut(btnThanhToan, "Thanh toan", Xanhla, XanhlaDam)
        btnThanhToan.Dock = DockStyle.Fill
        btnThanhToan.Margin = New Padding(4, 4, 0, 4)
        AddHandler btnLuu.Click, AddressOf btnLuu_Click
        AddHandler btnThanhToan.Click, AddressOf btnThanhToan_Click
        pSave.Controls.Add(btnLuu, 0, 0)
        pSave.Controls.Add(btnThanhToan, 1, 0)
        inner.Controls.Add(pSave, 0, 4)

        card3.Controls.Add(inner)
        root.Controls.Add(card3, 2, 0)

        Me.Controls.Add(root)

        If Not _coQuyen Then
            btnThemMon.Enabled = False
            btnTang.Enabled = False
            btnGiam.Enabled = False
            btnXoaMon.Enabled = False
            btnLuu.Enabled = False
            btnThanhToan.Enabled = False
        End If

        NapBan()
        NapMon()
        VeLuoi()
    End Sub

    ' ----- Helper giao dien -----
    Private Function TaoCard() As Guna2Panel
        Return New Guna2Panel With {
            .Dock = DockStyle.Fill,
            .FillColor = Color.White,
            .BorderRadius = 12,
            .Margin = New Padding(8),
            .Padding = New Padding(14, 10, 14, 14)
        }
    End Function

    Private Function TaoTitle(text As String) As Label
        Return New Label With {
            .Text = text,
            .Dock = DockStyle.Top,
            .Height = 26,
            .Font = New Font("Segoe UI", 10, FontStyle.Bold),
            .ForeColor = Xanh,
            .BackColor = Color.White
        }
    End Function

    Private Sub StyleNut(b As Guna2Button, text As String, mau As Color, mauHover As Color)
        b.Text = text
        b.BorderRadius = 8
        b.FillColor = mau
        b.ForeColor = Color.White
        b.Font = New Font("Segoe UI", 9.5F, FontStyle.Bold)
        b.HoverState.FillColor = mauHover
    End Sub

    ' ----- Logic (giu nguyen) -----
    Private Sub NapBan()
        Dim dt = BanHangBLL.LayBan()
        dt.Columns.Add("HienThi", GetType(String))
        For Each r As DataRow In dt.Rows
            r("HienThi") = r("TenBan").ToString() & "   [" & r("TrangThai").ToString() & "]"
        Next
        _dangNapBan = True
        lstBan.DataSource = dt
        lstBan.DisplayMember = "HienThi"
        lstBan.ValueMember = "MaBan"
        lstBan.SelectedIndex = -1
        _dangNapBan = False
    End Sub

    Private Sub NapMon()
        _monTable = BanHangBLL.LayMonDeBan()
        lstMon.DataSource = _monTable
        lstMon.DisplayMember = "TenMon"
        lstMon.ValueMember = "MaMon"
        lstMon.SelectedIndex = -1
    End Sub

    Private Sub lstBan_Changed(sender As Object, e As EventArgs)
        If _dangNapBan Then Return
        If lstBan.SelectedValue Is Nothing OrElse Not (TypeOf lstBan.SelectedValue Is Integer) Then Return
        _maBanChon = CInt(lstBan.SelectedValue)
        lblBan.Text = "Ban: " & lstBan.Text
        _cart.Clear()
        Dim maHD = BanHangBLL.LayHoaDonMo(_maBanChon)
        If maHD > 0 Then
            Dim dt = BanHangBLL.LayChiTiet(maHD)
            For Each r As DataRow In dt.Rows
                _cart.Add(New DongHoaDon With {
                    .MaMon = Convert.ToInt32(r("MaMon")),
                    .TenMon = r("TenMon").ToString(),
                    .DonGia = Convert.ToDecimal(r("DonGia")),
                    .SoLuong = Convert.ToInt32(r("SoLuong")),
                    .ThueSuat = Convert.ToDecimal(r("ThueSuat"))})
            Next
        End If
        VeLuoi()
    End Sub

    Private Sub VeLuoi()
        Dim dt As New DataTable()
        dt.Columns.Add("MaMon", GetType(Integer))
        dt.Columns.Add("TenMon", GetType(String))
        dt.Columns.Add("SoLuong", GetType(Integer))
        dt.Columns.Add("DonGia", GetType(Decimal))
        dt.Columns.Add("ThanhTien", GetType(Decimal))
        Dim tong As Decimal = 0
        For Each d In _cart
            dt.Rows.Add(d.MaMon, d.TenMon, d.SoLuong, d.DonGia, d.ThanhTien)
            tong += d.ThanhTien
        Next
        dgvCart.DataSource = dt
        If dgvCart.Columns.Contains("MaMon") Then dgvCart.Columns("MaMon").Visible = False
        If dgvCart.Columns.Contains("TenMon") Then dgvCart.Columns("TenMon").HeaderText = "Mon"
        If dgvCart.Columns.Contains("SoLuong") Then dgvCart.Columns("SoLuong").HeaderText = "SL"
        If dgvCart.Columns.Contains("DonGia") Then dgvCart.Columns("DonGia").HeaderText = "Don gia"
        If dgvCart.Columns.Contains("ThanhTien") Then dgvCart.Columns("ThanhTien").HeaderText = "Thanh tien"
        lblTamTinh.Text = "Tam tinh (chua thue/phi): " & tong.ToString("#,##0")
    End Sub

    Private Function MaMonTrenCart() As Integer
        If dgvCart.CurrentRow Is Nothing OrElse dgvCart.CurrentRow.DataBoundItem Is Nothing Then Return 0
        Return Convert.ToInt32(CType(dgvCart.CurrentRow.DataBoundItem, DataRowView).Row("MaMon"))
    End Function

    Private Sub btnThemMon_Click(sender As Object, e As EventArgs)
        If _maBanChon = 0 Then MessageBox.Show("Chon ban truoc.") : Return
        If lstMon.SelectedValue Is Nothing OrElse Not (TypeOf lstMon.SelectedValue Is Integer) Then Return
        Dim maMon = CInt(lstMon.SelectedValue)
        Dim dong = _cart.FirstOrDefault(Function(x) x.MaMon = maMon)
        If dong IsNot Nothing Then
            dong.SoLuong += 1
        Else
            Dim row = _monTable.Select("MaMon=" & maMon)(0)
            _cart.Add(BanHangBLL.TaoDong(maMon, row("TenMon").ToString(),
                                         Convert.ToDecimal(row("DonGia")), row("ThueSuat"), _thueMacDinh))
        End If
        VeLuoi()
    End Sub

    Private Sub btnTang_Click(sender As Object, e As EventArgs)
        Dim ma = MaMonTrenCart() : If ma = 0 Then Return
        Dim d = _cart.FirstOrDefault(Function(x) x.MaMon = ma)
        If d IsNot Nothing Then
            d.SoLuong += 1
            VeLuoi()
        End If
    End Sub

    Private Sub btnGiam_Click(sender As Object, e As EventArgs)
        Dim ma = MaMonTrenCart() : If ma = 0 Then Return
        Dim d = _cart.FirstOrDefault(Function(x) x.MaMon = ma)
        If d IsNot Nothing Then
            d.SoLuong -= 1
            If d.SoLuong <= 0 Then _cart.Remove(d)
            VeLuoi()
        End If
    End Sub

    Private Sub btnXoaMon_Click(sender As Object, e As EventArgs)
        Dim ma = MaMonTrenCart() : If ma = 0 Then Return
        Dim d = _cart.FirstOrDefault(Function(x) x.MaMon = ma)
        If d IsNot Nothing Then
            _cart.Remove(d)
            VeLuoi()
        End If
    End Sub

    Private Sub btnLuu_Click(sender As Object, e As EventArgs)
        If _maBanChon = 0 Then MessageBox.Show("Chon ban.") : Return
        If _cart.Count = 0 Then MessageBox.Show("Chua co mon nao.") : Return
        Try
            BanHangBLL.LuuHoaDon(_maBanChon, PhienLamViec.NguoiDung.MaNV, "TaiBan", _cart)
            MessageBox.Show("Da luu hoa don. Ban da chuyen sang 'Dang phuc vu'.")
        Catch ex As Exception
            MessageBox.Show("Loi luu: " & ex.Message)
        End Try
    End Sub

    Private Sub btnThanhToan_Click(sender As Object, e As EventArgs)
        If _maBanChon = 0 Then MessageBox.Show("Chon ban.") : Return
        If _cart.Count = 0 Then MessageBox.Show("Chua co mon nao.") : Return
        Try
            Dim maHD = BanHangBLL.LuuHoaDon(_maBanChon, PhienLamViec.NguoiDung.MaNV, "TaiBan", _cart)
            Using f As New FormThanhToan(maHD, _maBanChon)
                If f.ShowDialog(Me) = DialogResult.OK Then
                    _cart.Clear()
                    _maBanChon = 0
                    lblBan.Text = "Chua chon ban"
                    NapBan()
                    VeLuoi()
                End If
            End Using
        Catch ex As Exception
            MessageBox.Show("Loi: " & ex.Message)
        End Try
    End Sub

End Class
