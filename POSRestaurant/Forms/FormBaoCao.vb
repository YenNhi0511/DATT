' ============================================================
' FormBaoCao.vb  -  dat trong thu muc Forms
' Bao cao doanh thu theo khoang ngay + mon ban chay + xuat Excel.
' Phan quyen XEM_BAOCAO.
' ============================================================

Imports System.Data
Imports System.Diagnostics
Imports System.Drawing
Imports System.Windows.Forms
Imports ClosedXML.Excel

Public Class FormBaoCao
    Inherits Form

    Private ReadOnly dtpTu As New DateTimePicker()
    Private ReadOnly dtpDen As New DateTimePicker()
    Private ReadOnly btnXem As New Button()
    Private ReadOnly btnXuat As New Button()
    Private ReadOnly lblTongHop As New Label()
    Private ReadOnly dgvHoaDon As New DataGridView()
    Private ReadOnly dgvMon As New DataGridView()

    Public Sub New()
        Me.Text = "Bao cao doanh thu"
        Me.ClientSize = New Size(880, 600)
        Me.StartPosition = FormStartPosition.CenterParent

        ' --- Khu tren: chon ngay + tong hop ---
        Dim pTop As New TableLayoutPanel With {.Dock = DockStyle.Top, .Height = 120, .ColumnCount = 1, .RowCount = 2}
        pTop.RowStyles.Add(New RowStyle(SizeType.Absolute, 44))
        pTop.RowStyles.Add(New RowStyle(SizeType.Percent, 100))

        Dim flow As New FlowLayoutPanel With {.Dock = DockStyle.Fill}
        dtpTu.Format = DateTimePickerFormat.Short
        dtpDen.Format = DateTimePickerFormat.Short
        dtpTu.Width = 110
        dtpDen.Width = 110
        dtpTu.Value = DateTime.Today.AddDays(-30)
        dtpDen.Value = DateTime.Today
        btnXem.Text = "Xem"
        btnXuat.Text = "Xuat Excel"
        btnXem.Size = New Size(80, 28)
        btnXuat.Size = New Size(100, 28)
        AddHandler btnXem.Click, Sub(s, e) NapBaoCao()
        AddHandler btnXuat.Click, Sub(s, e) XuatExcel()
        flow.Controls.Add(TaoNhan("Tu ngay:"))
        flow.Controls.Add(dtpTu)
        flow.Controls.Add(TaoNhan("Den ngay:"))
        flow.Controls.Add(dtpDen)
        flow.Controls.Add(btnXem)
        flow.Controls.Add(btnXuat)
        pTop.Controls.Add(flow, 0, 0)

        lblTongHop.Dock = DockStyle.Fill
        lblTongHop.Font = New Font("Segoe UI", 10)
        pTop.Controls.Add(lblTongHop, 0, 1)

        ' --- Tab: hoa don / mon ban chay ---
        Dim tabs As New TabControl With {.Dock = DockStyle.Fill}
        Dim tp1 As New TabPage("Hoa don")
        ThietLapLuoi(dgvHoaDon)
        tp1.Controls.Add(dgvHoaDon)
        Dim tp2 As New TabPage("Mon ban chay")
        ThietLapLuoi(dgvMon)
        tp2.Controls.Add(dgvMon)
        tabs.TabPages.Add(tp1)
        tabs.TabPages.Add(tp2)

        Me.Controls.Add(pTop)
        Me.Controls.Add(tabs)

        NapBaoCao()
    End Sub

    Private Function TaoNhan(text As String) As Label
        Return New Label With {.Text = text, .AutoSize = True, .Margin = New Padding(8, 8, 2, 0)}
    End Function

    Private Sub ThietLapLuoi(g As DataGridView)
        g.Dock = DockStyle.Fill
        g.ReadOnly = True
        g.AllowUserToAddRows = False
        g.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        g.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
    End Sub

    Private Sub NapBaoCao()
        Dim tu = dtpTu.Value.Date
        Dim den = dtpDen.Value.Date.AddDays(1)

        Dim th = ThongKeDAL.DoanhThuTongHop(tu, den)
        lblTongHop.Text =
            $"So hoa don: {Convert.ToInt32(th("SoHoaDon"))}        " &
            $"Tien hang: {Convert.ToDecimal(th("TongTienHang")):#,##0}        " &
            $"Thue: {Convert.ToDecimal(th("TongThue")):#,##0}" & vbCrLf &
            $"Phi phuc vu: {Convert.ToDecimal(th("TongPhi")):#,##0}        " &
            $"Giam gia: {Convert.ToDecimal(th("TongGiam")):#,##0}" & vbCrLf & vbCrLf &
            $"TONG DOANH THU: {Convert.ToDecimal(th("TongDoanhThu")):#,##0}"

        dgvHoaDon.DataSource = ThongKeDAL.DanhSachHoaDon(tu, den)
        If dgvHoaDon.Columns.Contains("MaHD") Then dgvHoaDon.Columns("MaHD").HeaderText = "Ma HD"
        If dgvHoaDon.Columns.Contains("ThoiGianThanhToan") Then dgvHoaDon.Columns("ThoiGianThanhToan").HeaderText = "Gio thanh toan"
        If dgvHoaDon.Columns.Contains("TenBan") Then dgvHoaDon.Columns("TenBan").HeaderText = "Ban"
        If dgvHoaDon.Columns.Contains("HoTen") Then dgvHoaDon.Columns("HoTen").HeaderText = "Nhan vien"
        If dgvHoaDon.Columns.Contains("ThanhToan") Then dgvHoaDon.Columns("ThanhToan").HeaderText = "Thanh toan"
        If dgvHoaDon.Columns.Contains("HinhThucThanhToan") Then dgvHoaDon.Columns("HinhThucThanhToan").HeaderText = "Hinh thuc"

        dgvMon.DataSource = ThongKeDAL.MonBanChay(tu, den)
        If dgvMon.Columns.Contains("TenMon") Then dgvMon.Columns("TenMon").HeaderText = "Mon"
        If dgvMon.Columns.Contains("SoLuong") Then dgvMon.Columns("SoLuong").HeaderText = "So luong"
        If dgvMon.Columns.Contains("DoanhThu") Then dgvMon.Columns("DoanhThu").HeaderText = "Doanh thu"
    End Sub

    Private Sub XuatExcel()
        Using sfd As New SaveFileDialog()
            sfd.Filter = "Excel (*.xlsx)|*.xlsx"
            sfd.FileName = "BaoCaoDoanhThu.xlsx"
            If sfd.ShowDialog() <> DialogResult.OK Then Return

            Dim tu = dtpTu.Value.Date
            Dim den = dtpDen.Value.Date.AddDays(1)
            Try
                Dim th = ThongKeDAL.DoanhThuTongHop(tu, den)
                Dim dsHD = ThongKeDAL.DanhSachHoaDon(tu, den)
                Dim dsMon = ThongKeDAL.MonBanChay(tu, den)

                Using wb As New XLWorkbook()
                    Dim ws = wb.Worksheets.Add("BaoCao")
                    Dim r As Integer = 1

                    ws.Cell(r, 1).Value = "BAO CAO DOANH THU"
                    ws.Cell(r, 1).Style.Font.Bold = True
                    ws.Cell(r, 1).Style.Font.FontSize = 14
                    r += 1
                    ws.Cell(r, 1).Value = $"Tu {dtpTu.Value:dd/MM/yyyy} den {dtpDen.Value:dd/MM/yyyy}"
                    r += 2

                    DongTien(ws, r, "So hoa don:", Convert.ToInt32(th("SoHoaDon")), False) : r += 1
                    DongTien(ws, r, "Tien hang:", Convert.ToDecimal(th("TongTienHang")), False) : r += 1
                    DongTien(ws, r, "Thue:", Convert.ToDecimal(th("TongThue")), False) : r += 1
                    DongTien(ws, r, "Phi phuc vu:", Convert.ToDecimal(th("TongPhi")), False) : r += 1
                    DongTien(ws, r, "Giam gia:", Convert.ToDecimal(th("TongGiam")), False) : r += 1
                    DongTien(ws, r, "TONG DOANH THU:", Convert.ToDecimal(th("TongDoanhThu")), True) : r += 2

                    ' Danh sach hoa don
                    ws.Cell(r, 1).Value = "DANH SACH HOA DON"
                    ws.Cell(r, 1).Style.Font.Bold = True
                    r += 1
                    ws.Cell(r, 1).Value = "Ma HD"
                    ws.Cell(r, 2).Value = "Gio thanh toan"
                    ws.Cell(r, 3).Value = "Ban"
                    ws.Cell(r, 4).Value = "Nhan vien"
                    ws.Cell(r, 5).Value = "Thanh toan"
                    ws.Cell(r, 6).Value = "Hinh thuc"
                    ws.Range(r, 1, r, 6).Style.Font.Bold = True
                    r += 1
                    For Each row As DataRow In dsHD.Rows
                        ws.Cell(r, 1).Value = Convert.ToInt32(row("MaHD"))
                        ws.Cell(r, 2).Value = Convert.ToDateTime(row("ThoiGianThanhToan")).ToString("dd/MM/yyyy HH:mm")
                        ws.Cell(r, 3).Value = row("TenBan").ToString()
                        ws.Cell(r, 4).Value = row("HoTen").ToString()
                        ws.Cell(r, 5).Value = Convert.ToDecimal(row("ThanhToan"))
                        ws.Cell(r, 5).Style.NumberFormat.Format = "#,##0"
                        ws.Cell(r, 6).Value = row("HinhThucThanhToan").ToString()
                        r += 1
                    Next
                    r += 1

                    ' Mon ban chay
                    ws.Cell(r, 1).Value = "MON BAN CHAY"
                    ws.Cell(r, 1).Style.Font.Bold = True
                    r += 1
                    ws.Cell(r, 1).Value = "Mon"
                    ws.Cell(r, 2).Value = "So luong"
                    ws.Cell(r, 3).Value = "Doanh thu"
                    ws.Range(r, 1, r, 3).Style.Font.Bold = True
                    r += 1
                    For Each row As DataRow In dsMon.Rows
                        ws.Cell(r, 1).Value = row("TenMon").ToString()
                        ws.Cell(r, 2).Value = Convert.ToInt32(row("SoLuong"))
                        ws.Cell(r, 3).Value = Convert.ToDecimal(row("DoanhThu"))
                        ws.Cell(r, 3).Style.NumberFormat.Format = "#,##0"
                        r += 1
                    Next

                    ws.Columns().AdjustToContents()
                    wb.SaveAs(sfd.FileName)
                End Using

                If MessageBox.Show("Da xuat bao cao. Mo file ngay?", "Xong",
                                   MessageBoxButtons.YesNo) = DialogResult.Yes Then
                    Process.Start(New ProcessStartInfo(sfd.FileName) With {.UseShellExecute = True})
                End If
            Catch ex As Exception
                MessageBox.Show("Loi xuat bao cao: " & ex.Message)
            End Try
        End Using
    End Sub

    Private Shared Sub DongTien(ws As IXLWorksheet, r As Integer, nhan As String, giaTri As Object, dam As Boolean)
        ws.Cell(r, 1).Value = nhan
        If TypeOf giaTri Is Integer Then
            ws.Cell(r, 2).Value = CInt(giaTri)
        Else
            ws.Cell(r, 2).Value = CDec(giaTri)
            ws.Cell(r, 2).Style.NumberFormat.Format = "#,##0"
        End If
        If dam Then
            ws.Cell(r, 1).Style.Font.Bold = True
            ws.Cell(r, 2).Style.Font.Bold = True
        End If
    End Sub

End Class
