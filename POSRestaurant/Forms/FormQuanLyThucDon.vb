' ============================================================
' FormQuanLyThucDon.vb  -  thu muc Forms  (BAN CAP NHAT - them Import Excel)
' Quan ly thuc don (them/sua/xoa + import Excel). Phan quyen QL_THUCDON.
' ============================================================

Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms
Imports ClosedXML.Excel

Public Class FormQuanLyThucDon
    Inherits Form

    Private ReadOnly dgv As New DataGridView()
    Private ReadOnly txtTen As New TextBox()
    Private ReadOnly cboNhom As New ComboBox()
    Private ReadOnly txtGia As New TextBox()
    Private ReadOnly txtDonVi As New TextBox()
    Private ReadOnly txtThue As New TextBox()
    Private ReadOnly chkDangBan As New CheckBox()
    Private ReadOnly btnThem As New Button()
    Private ReadOnly btnCapNhat As New Button()
    Private ReadOnly btnXoa As New Button()
    Private ReadOnly btnLamMoi As New Button()
    Private ReadOnly btnImport As New Button()
    Private ReadOnly btnTaoMau As New Button()

    Private _maMonDangChon As Integer = 0
    Private ReadOnly _coQuyenSua As Boolean = PhienLamViec.CoQuyen("QL_THUCDON")

    Public Sub New()
        Me.Text = "Quan ly thuc don"
        Me.ClientSize = New Size(860, 560)
        Me.StartPosition = FormStartPosition.CenterParent

        ' --- Luoi danh sach mon ---
        dgv.Dock = DockStyle.Fill
        dgv.ReadOnly = True
        dgv.AllowUserToAddRows = False
        dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dgv.MultiSelect = False
        dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        AddHandler dgv.SelectionChanged, AddressOf dgv_SelectionChanged

        ' --- Khu nhap lieu ben duoi ---
        Dim panel As New TableLayoutPanel With {
            .Dock = DockStyle.Bottom,
            .Height = 195,
            .ColumnCount = 4,
            .Padding = New Padding(10)
        }
        panel.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 95))
        panel.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))
        panel.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 95))
        panel.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50))

        panel.Controls.Add(TaoNhan("Ten mon:"), 0, 0)
        txtTen.Dock = DockStyle.Fill
        panel.Controls.Add(txtTen, 1, 0)
        panel.Controls.Add(TaoNhan("Nhom:"), 2, 0)
        cboNhom.Dock = DockStyle.Fill
        cboNhom.DropDownStyle = ComboBoxStyle.DropDownList
        panel.Controls.Add(cboNhom, 3, 0)

        panel.Controls.Add(TaoNhan("Don gia:"), 0, 1)
        txtGia.Dock = DockStyle.Fill
        panel.Controls.Add(txtGia, 1, 1)
        panel.Controls.Add(TaoNhan("Don vi:"), 2, 1)
        txtDonVi.Dock = DockStyle.Fill
        panel.Controls.Add(txtDonVi, 3, 1)

        panel.Controls.Add(TaoNhan("Thue suat %:"), 0, 2)
        txtThue.Dock = DockStyle.Fill
        panel.Controls.Add(txtThue, 1, 2)
        chkDangBan.Text = "Dang ban"
        chkDangBan.Checked = True
        chkDangBan.Dock = DockStyle.Fill
        panel.Controls.Add(chkDangBan, 3, 2)

        ' Hang nut
        Dim flow As New FlowLayoutPanel With {.Dock = DockStyle.Fill}
        btnThem.Text = "Them"
        btnCapNhat.Text = "Cap nhat"
        btnXoa.Text = "Xoa"
        btnLamMoi.Text = "Lam moi"
        btnImport.Text = "Import Excel"
        btnTaoMau.Text = "Tao file mau"
        AddHandler btnThem.Click, AddressOf btnThem_Click
        AddHandler btnCapNhat.Click, AddressOf btnCapNhat_Click
        AddHandler btnXoa.Click, AddressOf btnXoa_Click
        AddHandler btnLamMoi.Click, AddressOf btnLamMoi_Click
        AddHandler btnImport.Click, AddressOf btnImport_Click
        AddHandler btnTaoMau.Click, AddressOf btnTaoMau_Click
        btnThem.Size = New Size(95, 34)
        btnCapNhat.Size = New Size(95, 34)
        btnXoa.Size = New Size(95, 34)
        btnLamMoi.Size = New Size(95, 34)
        btnImport.Size = New Size(110, 34)
        btnTaoMau.Size = New Size(115, 34)
        flow.Controls.Add(btnThem)
        flow.Controls.Add(btnCapNhat)
        flow.Controls.Add(btnXoa)
        flow.Controls.Add(btnLamMoi)
        flow.Controls.Add(btnImport)
        flow.Controls.Add(btnTaoMau)
        panel.Controls.Add(flow, 0, 3)
        panel.SetColumnSpan(flow, 4)

        Me.Controls.Add(dgv)
        Me.Controls.Add(panel)

        ' --- Phan quyen: khong co quyen QL_THUCDON thi chi xem ---
        If Not _coQuyenSua Then
            txtTen.Enabled = False
            cboNhom.Enabled = False
            txtGia.Enabled = False
            txtDonVi.Enabled = False
            txtThue.Enabled = False
            chkDangBan.Enabled = False
            btnThem.Enabled = False
            btnCapNhat.Enabled = False
            btnXoa.Enabled = False
            btnImport.Enabled = False
        End If

        NapNhomMon()
        NapDanhSach()
        XoaForm()
    End Sub

    Private Function TaoNhan(text As String) As Label
        Return New Label With {
            .Text = text,
            .TextAlign = ContentAlignment.MiddleLeft,
            .Dock = DockStyle.Fill
        }
    End Function

    Private Sub NapNhomMon()
        Dim dt = ThucDonDAL.LayNhomMon()
        cboNhom.DataSource = dt
        cboNhom.DisplayMember = "TenNhom"
        cboNhom.ValueMember = "MaNhom"
        cboNhom.SelectedIndex = -1
    End Sub

    Private Sub NapDanhSach()
        dgv.DataSource = ThucDonDAL.LayDanhSachMon()
        If dgv.Columns.Contains("MaNhom") Then dgv.Columns("MaNhom").Visible = False
        If dgv.Columns.Contains("MaMon") Then dgv.Columns("MaMon").HeaderText = "Ma"
        If dgv.Columns.Contains("TenMon") Then dgv.Columns("TenMon").HeaderText = "Ten mon"
        If dgv.Columns.Contains("TenNhom") Then dgv.Columns("TenNhom").HeaderText = "Nhom"
        If dgv.Columns.Contains("DonGia") Then dgv.Columns("DonGia").HeaderText = "Don gia"
        If dgv.Columns.Contains("DonViTinh") Then dgv.Columns("DonViTinh").HeaderText = "DVT"
        If dgv.Columns.Contains("ThueSuat") Then dgv.Columns("ThueSuat").HeaderText = "Thue %"
        If dgv.Columns.Contains("DangBan") Then dgv.Columns("DangBan").HeaderText = "Dang ban"
    End Sub

    Private Sub dgv_SelectionChanged(sender As Object, e As EventArgs)
        If dgv.CurrentRow Is Nothing OrElse dgv.CurrentRow.DataBoundItem Is Nothing Then Return
        Dim r = CType(dgv.CurrentRow.DataBoundItem, DataRowView).Row
        _maMonDangChon = Convert.ToInt32(r("MaMon"))
        txtTen.Text = r("TenMon").ToString()
        If IsDBNull(r("MaNhom")) Then
            cboNhom.SelectedIndex = -1
        Else
            cboNhom.SelectedValue = Convert.ToInt32(r("MaNhom"))
        End If
        txtGia.Text = r("DonGia").ToString()
        txtDonVi.Text = r("DonViTinh").ToString()
        txtThue.Text = If(IsDBNull(r("ThueSuat")), "", r("ThueSuat").ToString())
        chkDangBan.Checked = Convert.ToBoolean(r("DangBan"))
    End Sub

    Private Sub XoaForm()
        _maMonDangChon = 0
        txtTen.Clear()
        txtGia.Clear()
        txtDonVi.Clear()
        txtThue.Clear()
        cboNhom.SelectedIndex = -1
        chkDangBan.Checked = True
    End Sub

    Private Function HopLe() As Boolean
        If String.IsNullOrWhiteSpace(txtTen.Text) Then
            MessageBox.Show("Nhap ten mon.") : Return False
        End If
        If cboNhom.SelectedIndex < 0 Then
            MessageBox.Show("Chon nhom mon.") : Return False
        End If
        Dim gia As Decimal
        If Not Decimal.TryParse(txtGia.Text, gia) OrElse gia < 0 Then
            MessageBox.Show("Don gia khong hop le.") : Return False
        End If
        Return True
    End Function

    Private Function LayThueSuat() As Object
        If String.IsNullOrWhiteSpace(txtThue.Text) Then Return Nothing
        Dim t As Decimal
        If Decimal.TryParse(txtThue.Text, t) Then Return t
        Return Nothing
    End Function

    Private Sub btnThem_Click(sender As Object, e As EventArgs)
        If Not HopLe() Then Return
        Try
            ThucDonDAL.ThemMon(txtTen.Text.Trim(), CInt(cboNhom.SelectedValue),
                               CDec(txtGia.Text), txtDonVi.Text.Trim(),
                               LayThueSuat(), chkDangBan.Checked)
            NapDanhSach()
            XoaForm()
            MessageBox.Show("Da them mon.")
        Catch ex As Exception
            MessageBox.Show("Loi: " & ex.Message)
        End Try
    End Sub

    Private Sub btnCapNhat_Click(sender As Object, e As EventArgs)
        If _maMonDangChon = 0 Then
            MessageBox.Show("Chon mot mon trong danh sach de cap nhat.") : Return
        End If
        If Not HopLe() Then Return
        Try
            ThucDonDAL.SuaMon(_maMonDangChon, txtTen.Text.Trim(), CInt(cboNhom.SelectedValue),
                              CDec(txtGia.Text), txtDonVi.Text.Trim(),
                              LayThueSuat(), chkDangBan.Checked)
            NapDanhSach()
            XoaForm()
            MessageBox.Show("Da cap nhat.")
        Catch ex As Exception
            MessageBox.Show("Loi: " & ex.Message)
        End Try
    End Sub

    Private Sub btnXoa_Click(sender As Object, e As EventArgs)
        If _maMonDangChon = 0 Then
            MessageBox.Show("Chon mot mon de xoa.") : Return
        End If
        If MessageBox.Show("Xoa mon nay?", "Xac nhan", MessageBoxButtons.YesNo) <> DialogResult.Yes Then Return
        Try
            ThucDonDAL.XoaMon(_maMonDangChon)
            NapDanhSach()
            XoaForm()
        Catch ex As Exception
            MessageBox.Show("Khong xoa duoc (co the mon da duoc dung trong hoa don)." & vbCrLf &
                            "Nen bo tick 'Dang ban' thay vi xoa." & vbCrLf & ex.Message)
        End Try
    End Sub

    Private Sub btnLamMoi_Click(sender As Object, e As EventArgs)
        NapDanhSach()
        XoaForm()
    End Sub

    ' --- Import tu Excel ---
    Private Sub btnImport_Click(sender As Object, e As EventArgs)
        Using ofd As New OpenFileDialog()
            ofd.Filter = "Excel (*.xlsx)|*.xlsx"
            If ofd.ShowDialog() <> DialogResult.OK Then Return

            Dim ds As New List(Of MonImport)
            Dim loiDong As New List(Of Integer)
            Try
                Using wb As New XLWorkbook(ofd.FileName)
                    Dim ws = wb.Worksheet(1)
                    Dim lastUsed = ws.LastRowUsed()
                    If lastUsed Is Nothing Then
                        MessageBox.Show("File rong.") : Return
                    End If
                    Dim lastRow = lastUsed.RowNumber()

                    ' Bo qua dong tieu de (dong 1), doc tu dong 2
                    For r = 2 To lastRow
                        Dim tenMon = ws.Cell(r, 1).GetString().Trim()
                        Dim tenNhom = ws.Cell(r, 2).GetString().Trim()
                        Dim giaStr = ws.Cell(r, 3).GetString().Trim()
                        Dim dvt = ws.Cell(r, 4).GetString().Trim()
                        Dim thueStr = ws.Cell(r, 5).GetString().Trim()

                        ' Dong trong hoan toan -> bo qua
                        If tenMon = "" AndAlso giaStr = "" AndAlso tenNhom = "" Then Continue For

                        Dim gia As Decimal
                        If tenMon = "" OrElse Not Decimal.TryParse(giaStr, gia) OrElse gia < 0 Then
                            loiDong.Add(r) : Continue For
                        End If

                        Dim thue As Object = Nothing
                        Dim t As Decimal
                        If thueStr <> "" AndAlso Decimal.TryParse(thueStr, t) Then thue = t

                        ds.Add(New MonImport With {
                            .TenMon = tenMon, .TenNhom = tenNhom, .DonGia = gia,
                            .DonViTinh = dvt, .ThueSuat = thue})
                    Next
                End Using
            Catch ex As Exception
                MessageBox.Show("Khong doc duoc file: " & ex.Message) : Return
            End Try

            If ds.Count = 0 Then
                MessageBox.Show("Khong co dong hop le de nhap.") : Return
            End If

            Try
                Dim soNhap = ThucDonDAL.ImportMon(ds)
                NapNhomMon()
                NapDanhSach()
                XoaForm()
                Dim tb = $"Da nhap {soNhap} mon."
                If loiDong.Count > 0 Then
                    tb &= vbCrLf & $"Bo qua {loiDong.Count} dong loi: " & String.Join(", ", loiDong)
                End If
                MessageBox.Show(tb)
            Catch ex As Exception
                MessageBox.Show("Loi khi nhap (da huy toan bo): " & ex.Message)
            End Try
        End Using
    End Sub

    ' --- Tao file Excel mau de biet dinh dang cot ---
    Private Sub btnTaoMau_Click(sender As Object, e As EventArgs)
        Using sfd As New SaveFileDialog()
            sfd.Filter = "Excel (*.xlsx)|*.xlsx"
            sfd.FileName = "MauThucDon.xlsx"
            If sfd.ShowDialog() <> DialogResult.OK Then Return
            Try
                Using wb As New XLWorkbook()
                    Dim ws = wb.Worksheets.Add("ThucDon")
                    ws.Cell(1, 1).Value = "Ten mon"
                    ws.Cell(1, 2).Value = "Nhom"
                    ws.Cell(1, 3).Value = "Don gia"
                    ws.Cell(1, 4).Value = "Don vi"
                    ws.Cell(1, 5).Value = "Thue suat (de trong = mac dinh)"
                    ws.Row(1).Style.Font.Bold = True
                    ws.Cell(2, 1).Value = "Pho bo"
                    ws.Cell(2, 2).Value = "Mon chinh"
                    ws.Cell(2, 3).Value = 60000
                    ws.Cell(2, 4).Value = "To"
                    ws.Cell(3, 1).Value = "Cafe sua"
                    ws.Cell(3, 2).Value = "Do uong"
                    ws.Cell(3, 3).Value = 25000
                    ws.Cell(3, 4).Value = "Ly"
                    ws.Columns().AdjustToContents()
                    wb.SaveAs(sfd.FileName)
                End Using
                MessageBox.Show("Da tao file mau. Dien du lieu roi dung nut Import Excel de nhap.")
            Catch ex As Exception
                MessageBox.Show("Loi tao file: " & ex.Message)
            End Try
        End Using
    End Sub

End Class
