' ============================================================
' FormBep.vb  -  dat trong thu muc Forms
' Man hinh bep: xem mon can lam + cap nhat trang thai che bien.
' Phan quyen BEP_CAPNHAT. Co tu dong lam moi.
' ============================================================

Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Public Class FormBep
    Inherits Form

    Private ReadOnly dgv As New DataGridView()
    Private ReadOnly btnBatDau As New Button()
    Private ReadOnly btnXong As New Button()
    Private ReadOnly btnPhucVu As New Button()
    Private ReadOnly btnLamMoi As New Button()
    Private ReadOnly chkAuto As New CheckBox()
    Private ReadOnly _timer As New Timer()

    Private ReadOnly _coQuyen As Boolean = PhienLamViec.CoQuyen("BEP_CAPNHAT")

    Public Sub New()
        Me.Text = "Man hinh bep"
        Me.ClientSize = New Size(820, 540)
        Me.StartPosition = FormStartPosition.CenterParent

        dgv.Dock = DockStyle.Fill
        dgv.ReadOnly = True
        dgv.AllowUserToAddRows = False
        dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dgv.MultiSelect = False
        dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill

        Dim pBottom As New FlowLayoutPanel With {.Dock = DockStyle.Bottom, .Height = 52, .Padding = New Padding(6)}
        btnBatDau.Text = "Bat dau lam"
        btnXong.Text = "Xong"
        btnPhucVu.Text = "Da phuc vu"
        btnLamMoi.Text = "Lam moi"
        btnBatDau.Size = New Size(110, 36)
        btnXong.Size = New Size(90, 36)
        btnPhucVu.Size = New Size(110, 36)
        btnLamMoi.Size = New Size(90, 36)
        AddHandler btnBatDau.Click, Sub(s, e) DoiTrangThai("DangLam")
        AddHandler btnXong.Click, Sub(s, e) DoiTrangThai("DaXong")
        AddHandler btnPhucVu.Click, Sub(s, e) DoiTrangThai("DaPhucVu")
        AddHandler btnLamMoi.Click, Sub(s, e) NapDanhSach()
        chkAuto.Text = "Tu dong lam moi (8s)"
        chkAuto.Checked = True
        chkAuto.AutoSize = True
        chkAuto.Margin = New Padding(15, 10, 0, 0)
        AddHandler chkAuto.CheckedChanged, Sub(s, e) _timer.Enabled = chkAuto.Checked
        pBottom.Controls.Add(btnBatDau)
        pBottom.Controls.Add(btnXong)
        pBottom.Controls.Add(btnPhucVu)
        pBottom.Controls.Add(btnLamMoi)
        pBottom.Controls.Add(chkAuto)

        Me.Controls.Add(dgv)
        Me.Controls.Add(pBottom)

        ' Khong co quyen -> chi xem
        If Not _coQuyen Then
            btnBatDau.Enabled = False
            btnXong.Enabled = False
            btnPhucVu.Enabled = False
        End If

        ' Tu dong lam moi
        _timer.Interval = 8000
        AddHandler _timer.Tick, Sub(s, e) NapDanhSach()
        _timer.Enabled = True
        AddHandler Me.FormClosed, Sub(s, e) _timer.Stop()

        NapDanhSach()
    End Sub

    Private Sub NapDanhSach()
        Dim ma = MaCTChon()  ' nho dong dang chon de chon lai sau khi nap
        dgv.DataSource = BepDAL.LayMonCanCheBien()
        If dgv.Columns.Contains("MaCT") Then dgv.Columns("MaCT").Visible = False
        If dgv.Columns.Contains("TenBan") Then dgv.Columns("TenBan").HeaderText = "Ban"
        If dgv.Columns.Contains("TenMon") Then dgv.Columns("TenMon").HeaderText = "Mon"
        If dgv.Columns.Contains("SoLuong") Then dgv.Columns("SoLuong").HeaderText = "SL"
        If dgv.Columns.Contains("ThoiGianGoi") Then dgv.Columns("ThoiGianGoi").HeaderText = "Gio goi"
        If dgv.Columns.Contains("TrangThaiCheBien") Then dgv.Columns("TrangThaiCheBien").HeaderText = "Trang thai"
        ToMau()
        ChonLai(ma)
    End Sub

    ' To mau dong theo trang thai cho de nhin
    Private Sub ToMau()
        For Each row As DataGridViewRow In dgv.Rows
            If row.DataBoundItem Is Nothing Then Continue For
            Dim tt = Convert.ToString(CType(row.DataBoundItem, DataRowView).Row("TrangThaiCheBien"))
            Select Case tt
                Case "DangLam" : row.DefaultCellStyle.BackColor = Color.LightGoldenrodYellow
                Case "DaXong" : row.DefaultCellStyle.BackColor = Color.LightGreen
                Case Else : row.DefaultCellStyle.BackColor = Color.White
            End Select
        Next
    End Sub

    Private Function MaCTChon() As Integer
        If dgv.CurrentRow Is Nothing OrElse dgv.CurrentRow.DataBoundItem Is Nothing Then Return 0
        Return Convert.ToInt32(CType(dgv.CurrentRow.DataBoundItem, DataRowView).Row("MaCT"))
    End Function

    ' Chon lai dong co MaCT da nho (giu nguyen vi tri sau khi lam moi)
    Private Sub ChonLai(maCT As Integer)
        If maCT = 0 Then Return
        For Each row As DataGridViewRow In dgv.Rows
            If row.DataBoundItem Is Nothing Then Continue For
            If Convert.ToInt32(CType(row.DataBoundItem, DataRowView).Row("MaCT")) = maCT Then
                row.Selected = True
                Return
            End If
        Next
    End Sub

    Private Sub DoiTrangThai(moi As String)
        Dim ma = MaCTChon()
        If ma = 0 Then MessageBox.Show("Chon mot mon.") : Return
        Try
            BepDAL.CapNhatTrangThai(ma, moi)
            NapDanhSach()
        Catch ex As Exception
            MessageBox.Show("Loi: " & ex.Message)
        End Try
    End Sub

End Class
