' ============================================================
' Theme.vb  -  dat trong thu muc Helpers
' Bang mau + ham style dung chung (nut, luoi, form). Code thuan, khong thu vien ngoai.
' ============================================================

Imports System.Drawing
Imports System.Windows.Forms

Public Class Theme

    ' --- Bang mau ---
    Public Shared ReadOnly Nen As Color = Color.FromArgb(245, 247, 250)      ' nen form
    Public Shared ReadOnly Chinh As Color = Color.FromArgb(33, 105, 180)     ' xanh chinh
    Public Shared ReadOnly ChinhDam As Color = Color.FromArgb(25, 85, 150)   ' xanh dam (hover)
    Public Shared ReadOnly Nguy As Color = Color.FromArgb(200, 70, 70)       ' do (nut xoa)
    Public Shared ReadOnly NguyDam As Color = Color.FromArgb(175, 55, 55)
    Public Shared ReadOnly ChuChinh As Color = Color.FromArgb(40, 45, 55)
    Public Shared ReadOnly VienLuoi As Color = Color.FromArgb(225, 228, 232)

    ' Ap dung chung cho mot form: nen + style cho moi nut/luoi/nhan ben trong
    Public Shared Sub ApDungChung(f As Form)
        f.BackColor = Nen
        DuyetControl(f)
    End Sub

    Private Shared Sub DuyetControl(parent As Control)
        For Each c As Control In parent.Controls
            If TypeOf c Is Button Then
                StyleNut(CType(c, Button))
            ElseIf TypeOf c Is DataGridView Then
                StyleLuoi(CType(c, DataGridView))
            ElseIf TypeOf c Is Label Then
                Dim lb = CType(c, Label)
                ' Chi doi mau nhan dang mac dinh (giu nguyen nhan da to mau co chu y)
                If lb.ForeColor = SystemColors.ControlText Then lb.ForeColor = ChuChinh
            End If
            If c.HasChildren Then DuyetControl(c)
        Next
    End Sub

    ' Nut phang: xanh chinh, hoac do neu la nut "Xoa"
    Public Shared Sub StyleNut(b As Button)
        b.FlatStyle = FlatStyle.Flat
        b.FlatAppearance.BorderSize = 0
        b.ForeColor = Color.White
        b.Cursor = Cursors.Hand
        b.UseVisualStyleBackColor = False
        If b.Text IsNot Nothing AndAlso b.Text.Trim().StartsWith("Xoa") Then
            b.BackColor = Nguy
            b.FlatAppearance.MouseOverBackColor = NguyDam
        Else
            b.BackColor = Chinh
            b.FlatAppearance.MouseOverBackColor = ChinhDam
        End If
    End Sub

    ' Luoi: header mau, dong xen ke, vien gon
    Public Shared Sub StyleLuoi(g As DataGridView)
        g.EnableHeadersVisualStyles = False
        g.BackgroundColor = Color.White
        g.BorderStyle = BorderStyle.None
        g.GridColor = VienLuoi
        g.RowHeadersVisible = False
        g.ColumnHeadersHeight = 34
        g.ColumnHeadersDefaultCellStyle.BackColor = Chinh
        g.ColumnHeadersDefaultCellStyle.ForeColor = Color.White
        g.ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI", 9.5F, FontStyle.Bold)
        g.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft
        g.DefaultCellStyle.SelectionBackColor = Color.FromArgb(210, 228, 245)
        g.DefaultCellStyle.SelectionForeColor = ChuChinh
        g.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252)
        g.RowTemplate.Height = 28
    End Sub

End Class
