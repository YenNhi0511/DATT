' ============================================================
' FormNhatKy.vb  -  dat trong thu muc Forms
' Xem nhat ky thao tac theo khoang ngay. Phan quyen XEM_BAOCAO.
' ============================================================

Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Public Class FormNhatKy
    Inherits Form

    Private ReadOnly dtpTu As New DateTimePicker()
    Private ReadOnly dtpDen As New DateTimePicker()
    Private ReadOnly btnXem As New Button()
    Private ReadOnly dgv As New DataGridView()

    Public Sub New()
        Me.Text = "Nhat ky thao tac"
        Me.ClientSize = New Size(880, 560)
        Me.StartPosition = FormStartPosition.CenterParent

        Dim pTop As New FlowLayoutPanel With {.Dock = DockStyle.Top, .Height = 44, .Padding = New Padding(6)}
        dtpTu.Format = DateTimePickerFormat.Short
        dtpDen.Format = DateTimePickerFormat.Short
        dtpTu.Width = 110
        dtpDen.Width = 110
        dtpTu.Value = DateTime.Today.AddDays(-30)
        dtpDen.Value = DateTime.Today
        btnXem.Text = "Xem"
        btnXem.Size = New Size(80, 28)
        AddHandler btnXem.Click, Sub(s, e) NapDanhSach()
        pTop.Controls.Add(TaoNhan("Tu ngay:"))
        pTop.Controls.Add(dtpTu)
        pTop.Controls.Add(TaoNhan("Den ngay:"))
        pTop.Controls.Add(dtpDen)
        pTop.Controls.Add(btnXem)

        dgv.Dock = DockStyle.Fill
        dgv.ReadOnly = True
        dgv.AllowUserToAddRows = False
        dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill

        Me.Controls.Add(pTop)
        Me.Controls.Add(dgv)

        NapDanhSach()
    End Sub

    Private Function TaoNhan(text As String) As Label
        Return New Label With {.Text = text, .AutoSize = True, .Margin = New Padding(8, 8, 2, 0)}
    End Function

    Private Sub NapDanhSach()
        Dim tu = dtpTu.Value.Date
        Dim den = dtpDen.Value.Date.AddDays(1)
        dgv.DataSource = NhatKy.LayNhatKy(tu, den)
        If dgv.Columns.Contains("ThoiGian") Then dgv.Columns("ThoiGian").HeaderText = "Thoi gian"
        If dgv.Columns.Contains("HoTen") Then dgv.Columns("HoTen").HeaderText = "Nhan vien"
        If dgv.Columns.Contains("HanhDong") Then dgv.Columns("HanhDong").HeaderText = "Hanh dong"
        If dgv.Columns.Contains("BangLienQuan") Then dgv.Columns("BangLienQuan").HeaderText = "Bang"
        If dgv.Columns.Contains("MaThamChieu") Then dgv.Columns("MaThamChieu").HeaderText = "Ma TC"
        If dgv.Columns.Contains("NoiDung") Then dgv.Columns("NoiDung").HeaderText = "Noi dung"
    End Sub

End Class
