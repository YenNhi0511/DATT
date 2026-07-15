' ============================================================
' FormPhanQuyen.vb  -  dat trong thu muc Forms
' Chon vai tro -> tick cac chuc nang -> luu. Phan quyen PHAN_QUYEN.
' ============================================================

Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Public Class FormPhanQuyen
    Inherits Form

    ' Muc chuc nang trong CheckedListBox (luu ma, hien ten)
    Private Class MucCN
        Public Property Ma As String
        Public Property Ten As String
        Public Overrides Function ToString() As String
            Return Ten & "   (" & Ma & ")"
        End Function
    End Class

    Private ReadOnly cboVaiTro As New ComboBox()
    Private ReadOnly clb As New CheckedListBox()
    Private ReadOnly btnLuu As New Button()
    Private ReadOnly _coQuyen As Boolean = PhienLamViec.CoQuyen("PHAN_QUYEN")

    Public Sub New()
        Me.Text = "Phan quyen vai tro"
        Me.ClientSize = New Size(480, 560)
        Me.StartPosition = FormStartPosition.CenterParent

        Dim pTop As New FlowLayoutPanel With {.Dock = DockStyle.Top, .Height = 46, .Padding = New Padding(8)}
        pTop.Controls.Add(New Label With {.Text = "Vai tro:", .AutoSize = True, .Margin = New Padding(4, 10, 4, 0)})
        cboVaiTro.Width = 240
        cboVaiTro.DropDownStyle = ComboBoxStyle.DropDownList
        AddHandler cboVaiTro.SelectedIndexChanged, Sub(s, e) NapQuyenLenCheck()
        pTop.Controls.Add(cboVaiTro)

        clb.Dock = DockStyle.Fill
        clb.CheckOnClick = True

        btnLuu.Text = "Luu phan quyen"
        btnLuu.Dock = DockStyle.Bottom
        btnLuu.Height = 42
        AddHandler btnLuu.Click, AddressOf btnLuu_Click

        ' Them theo thu tu: cac canh truoc, Fill (clb) sau cung
        Me.Controls.Add(pTop)
        Me.Controls.Add(btnLuu)
        Me.Controls.Add(clb)

        If Not _coQuyen Then
            clb.Enabled = False
            btnLuu.Enabled = False
        End If

        NapChucNang()
        NapVaiTro()
    End Sub

    Private Sub NapChucNang()
        Dim dt = PhanQuyenDAL.LayChucNang()
        clb.Items.Clear()
        For Each r As DataRow In dt.Rows
            clb.Items.Add(New MucCN With {.Ma = r("MaChucNang").ToString(), .Ten = r("TenChucNang").ToString()})
        Next
    End Sub

    Private Sub NapVaiTro()
        Dim dt = PhanQuyenDAL.LayVaiTro()
        ' Dat ValueMember/DisplayMember TRUOC DataSource: tranh su kien doi muc
        ' kich hoat khi ValueMember chua duoc gan (SelectedValue se la DataRowView).
        cboVaiTro.DisplayMember = "TenVaiTro"
        cboVaiTro.ValueMember = "MaVaiTro"
        cboVaiTro.DataSource = dt
    End Sub

    ' Tick cac chuc nang ma vai tro dang chon dang co
    Private Sub NapQuyenLenCheck()
        Dim sv = cboVaiTro.SelectedValue
        If sv Is Nothing OrElse Not (TypeOf sv Is Integer) Then Return
        Dim maVT = CInt(sv)
        Dim co = PhanQuyenDAL.LayQuyenCuaVaiTro(maVT)
        For i = 0 To clb.Items.Count - 1
            Dim m = CType(clb.Items(i), MucCN)
            clb.SetItemChecked(i, co.Contains(m.Ma))
        Next
    End Sub

    Private Sub btnLuu_Click(sender As Object, e As EventArgs)
        Dim sv = cboVaiTro.SelectedValue
        If sv Is Nothing OrElse Not (TypeOf sv Is Integer) Then Return
        Dim maVT = CInt(sv)

        Dim ds As New List(Of String)
        For Each item In clb.CheckedItems
            ds.Add(CType(item, MucCN).Ma)
        Next

        ' An toan: khong cho tu go quyen PHAN_QUYEN cua chinh vai tro minh (tranh tu khoa)
        If maVT = PhienLamViec.NguoiDung.MaVaiTro AndAlso Not ds.Contains("PHAN_QUYEN") Then
            MessageBox.Show("Khong the go quyen PHAN_QUYEN cua chinh vai tro ban dang dung.")
            Return
        End If

        Try
            PhanQuyenDAL.LuuQuyen(maVT, ds)
            MessageBox.Show("Da luu phan quyen." & vbCrLf &
                            "Nguoi dung lien quan can dang nhap lai de ap dung quyen moi.")
        Catch ex As Exception
            MessageBox.Show("Loi: " & ex.Message)
        End Try
    End Sub

End Class
