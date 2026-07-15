' ============================================================
' FormQuanLyBan.vb  -  dat trong thu muc Forms
' Quan ly khu vuc & ban (them/sua/xoa). Phan quyen QL_BAN.
' ============================================================

Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Public Class FormQuanLyBan
    Inherits Form

    Private ReadOnly dgv As New DataGridView()
    Private ReadOnly txtTen As New TextBox()
    Private ReadOnly cboKhuVuc As New ComboBox()
    Private ReadOnly txtSoCho As New TextBox()
    Private ReadOnly cboTrangThai As New ComboBox()
    Private ReadOnly btnThem As New Button()
    Private ReadOnly btnCapNhat As New Button()
    Private ReadOnly btnXoa As New Button()
    Private ReadOnly btnLamMoi As New Button()
    Private ReadOnly btnThemKhuVuc As New Button()

    Private _maBanDangChon As Integer = 0
    Private ReadOnly _coQuyen As Boolean = PhienLamViec.CoQuyen("QL_BAN")

    Public Sub New()
        Me.Text = "Quan ly khu vuc & ban"
        Me.ClientSize = New Size(820, 540)
        Me.StartPosition = FormStartPosition.CenterParent

        dgv.Dock = DockStyle.Fill
        dgv.ReadOnly = True
        dgv.AllowUserToAddRows = False
        dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dgv.MultiSelect = False
        dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        AddHandler dgv.SelectionChanged, AddressOf dgv_SelectionChanged

        Dim panel As New TableLayoutPanel With {
            .Dock = DockStyle.Bottom, .Height = 175, .ColumnCount = 4, .Padding = New Padding(10)
        }
        panel.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 95))
        panel.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))
        panel.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 95))
        panel.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))

        panel.Controls.Add(TaoNhan("Ten ban:"), 0, 0)
        txtTen.Dock = DockStyle.Fill
        panel.Controls.Add(txtTen, 1, 0)
        panel.Controls.Add(TaoNhan("Khu vuc:"), 2, 0)
        cboKhuVuc.Dock = DockStyle.Fill
        cboKhuVuc.DropDownStyle = ComboBoxStyle.DropDownList
        panel.Controls.Add(cboKhuVuc, 3, 0)

        panel.Controls.Add(TaoNhan("So cho:"), 0, 1)
        txtSoCho.Dock = DockStyle.Fill
        panel.Controls.Add(txtSoCho, 1, 1)
        panel.Controls.Add(TaoNhan("Trang thai:"), 2, 1)
        cboTrangThai.Dock = DockStyle.Fill
        cboTrangThai.DropDownStyle = ComboBoxStyle.DropDownList
        cboTrangThai.Items.AddRange(New Object() {"Trong", "DangPhucVu", "DatTruoc"})
        cboTrangThai.SelectedIndex = 0
        panel.Controls.Add(cboTrangThai, 3, 1)

        Dim flow As New FlowLayoutPanel With {.Dock = DockStyle.Fill}
        btnThem.Text = "Them"
        btnCapNhat.Text = "Cap nhat"
        btnXoa.Text = "Xoa"
        btnLamMoi.Text = "Lam moi"
        btnThemKhuVuc.Text = "Them khu vuc"
        AddHandler btnThem.Click, AddressOf btnThem_Click
        AddHandler btnCapNhat.Click, AddressOf btnCapNhat_Click
        AddHandler btnXoa.Click, AddressOf btnXoa_Click
        AddHandler btnLamMoi.Click, AddressOf btnLamMoi_Click
        AddHandler btnThemKhuVuc.Click, AddressOf btnThemKhuVuc_Click
        For Each b In New Button() {btnThem, btnCapNhat, btnXoa, btnLamMoi}
            b.Size = New Size(95, 34)
            flow.Controls.Add(b)
        Next
        btnThemKhuVuc.Size = New Size(120, 34)
        flow.Controls.Add(btnThemKhuVuc)
        panel.Controls.Add(flow, 0, 2)
        panel.SetColumnSpan(flow, 4)

        Me.Controls.Add(dgv)
        Me.Controls.Add(panel)

        If Not _coQuyen Then
            txtTen.Enabled = False
            cboKhuVuc.Enabled = False
            txtSoCho.Enabled = False
            cboTrangThai.Enabled = False
            btnThem.Enabled = False
            btnCapNhat.Enabled = False
            btnXoa.Enabled = False
            btnThemKhuVuc.Enabled = False
        End If

        NapKhuVuc()
        NapDanhSach()
        XoaForm()
    End Sub

    Private Function TaoNhan(text As String) As Label
        Return New Label With {
            .Text = text, .TextAlign = ContentAlignment.MiddleLeft, .Dock = DockStyle.Fill
        }
    End Function

    Private Sub NapKhuVuc()
        Dim dt = BanDAL.LayKhuVuc()
        cboKhuVuc.DataSource = dt
        cboKhuVuc.DisplayMember = "TenKhuVuc"
        cboKhuVuc.ValueMember = "MaKhuVuc"
        cboKhuVuc.SelectedIndex = -1
    End Sub

    Private Sub NapDanhSach()
        dgv.DataSource = BanDAL.LayDanhSachBan()
        If dgv.Columns.Contains("MaKhuVuc") Then dgv.Columns("MaKhuVuc").Visible = False
        If dgv.Columns.Contains("MaBan") Then dgv.Columns("MaBan").HeaderText = "Ma"
        If dgv.Columns.Contains("TenBan") Then dgv.Columns("TenBan").HeaderText = "Ten ban"
        If dgv.Columns.Contains("TenKhuVuc") Then dgv.Columns("TenKhuVuc").HeaderText = "Khu vuc"
        If dgv.Columns.Contains("SoCho") Then dgv.Columns("SoCho").HeaderText = "So cho"
        If dgv.Columns.Contains("TrangThai") Then dgv.Columns("TrangThai").HeaderText = "Trang thai"
    End Sub

    Private Sub dgv_SelectionChanged(sender As Object, e As EventArgs)
        If dgv.CurrentRow Is Nothing OrElse dgv.CurrentRow.DataBoundItem Is Nothing Then Return
        Dim r = CType(dgv.CurrentRow.DataBoundItem, DataRowView).Row
        _maBanDangChon = Convert.ToInt32(r("MaBan"))
        txtTen.Text = r("TenBan").ToString()
        If IsDBNull(r("MaKhuVuc")) Then
            cboKhuVuc.SelectedIndex = -1
        Else
            cboKhuVuc.SelectedValue = Convert.ToInt32(r("MaKhuVuc"))
        End If
        txtSoCho.Text = If(IsDBNull(r("SoCho")), "", r("SoCho").ToString())
        cboTrangThai.SelectedItem = r("TrangThai").ToString()
    End Sub

    Private Sub XoaForm()
        _maBanDangChon = 0
        txtTen.Clear()
        txtSoCho.Clear()
        cboKhuVuc.SelectedIndex = -1
        cboTrangThai.SelectedIndex = 0
    End Sub

    Private Function LayMaKhuVuc() As Object
        If cboKhuVuc.SelectedIndex < 0 Then Return Nothing
        Return CInt(cboKhuVuc.SelectedValue)
    End Function

    Private Function LaySoCho() As Object
        If String.IsNullOrWhiteSpace(txtSoCho.Text) Then Return Nothing
        Dim n As Integer
        If Integer.TryParse(txtSoCho.Text, n) AndAlso n > 0 Then Return n
        Return Nothing
    End Function

    Private Function HopLe() As Boolean
        If String.IsNullOrWhiteSpace(txtTen.Text) Then
            MessageBox.Show("Nhap ten ban.") : Return False
        End If
        If Not String.IsNullOrWhiteSpace(txtSoCho.Text) Then
            Dim n As Integer
            If Not Integer.TryParse(txtSoCho.Text, n) OrElse n <= 0 Then
                MessageBox.Show("So cho khong hop le.") : Return False
            End If
        End If
        Return True
    End Function

    Private Sub btnThem_Click(sender As Object, e As EventArgs)
        If Not HopLe() Then Return
        Try
            BanDAL.ThemBan(txtTen.Text.Trim(), LayMaKhuVuc(), LaySoCho(), cboTrangThai.SelectedItem.ToString())
            NapDanhSach()
            XoaForm()
            MessageBox.Show("Da them ban.")
        Catch ex As Exception
            MessageBox.Show("Loi: " & ex.Message)
        End Try
    End Sub

    Private Sub btnCapNhat_Click(sender As Object, e As EventArgs)
        If _maBanDangChon = 0 Then
            MessageBox.Show("Chon mot ban de cap nhat.") : Return
        End If
        If Not HopLe() Then Return
        Try
            BanDAL.SuaBan(_maBanDangChon, txtTen.Text.Trim(), LayMaKhuVuc(), LaySoCho(),
                          cboTrangThai.SelectedItem.ToString())
            NapDanhSach()
            XoaForm()
            MessageBox.Show("Da cap nhat.")
        Catch ex As Exception
            MessageBox.Show("Loi: " & ex.Message)
        End Try
    End Sub

    Private Sub btnXoa_Click(sender As Object, e As EventArgs)
        If _maBanDangChon = 0 Then
            MessageBox.Show("Chon mot ban de xoa.") : Return
        End If
        If MessageBox.Show("Xoa ban nay?", "Xac nhan", MessageBoxButtons.YesNo) <> DialogResult.Yes Then Return
        Try
            BanDAL.XoaBan(_maBanDangChon)
            NapDanhSach()
            XoaForm()
        Catch ex As Exception
            MessageBox.Show("Khong xoa duoc (co the ban da dung trong hoa don)." & vbCrLf & ex.Message)
        End Try
    End Sub

    Private Sub btnLamMoi_Click(sender As Object, e As EventArgs)
        NapDanhSach()
        XoaForm()
    End Sub

    Private Sub btnThemKhuVuc_Click(sender As Object, e As EventArgs)
        Dim ten = Microsoft.VisualBasic.Interaction.InputBox("Ten khu vuc moi:", "Them khu vuc", "").Trim()
        If ten = "" Then Return
        Try
            BanDAL.ThemKhuVuc(ten)
            NapKhuVuc()
            MessageBox.Show("Da them khu vuc.")
        Catch ex As Exception
            MessageBox.Show("Loi: " & ex.Message)
        End Try
    End Sub

End Class
