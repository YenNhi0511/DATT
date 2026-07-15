' ============================================================
' FormDangNhap.vb  -  thu muc Forms  (UI HIEN DAI - Guna.UI2)
' Yeu cau NuGet: Guna.UI2.WinForms
' ============================================================

Imports System.Drawing
Imports System.Windows.Forms
Imports Guna.UI2.WinForms

Public Class FormDangNhap
    Inherits Form

    Private ReadOnly txtTenDN As New Guna2TextBox()
    Private ReadOnly txtMatKhau As New Guna2TextBox()
    Private ReadOnly lblLoi As New Label()

    Public Sub New()
        Me.Text = "Dang nhap - POS Nha hang"
        Me.ClientSize = New Size(780, 470)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.FormBorderStyle = FormBorderStyle.FixedSingle
        Me.MaximizeBox = False
        Me.BackColor = Color.White

        Dim layout As New TableLayoutPanel With {.Dock = DockStyle.Fill, .ColumnCount = 2, .RowCount = 1}
        layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 45))
        layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 55))

        ' --- Trai: thuong hieu (gradient) ---
        Dim brand As New Guna2GradientPanel With {
            .Dock = DockStyle.Fill,
            .FillColor = Color.FromArgb(38, 120, 200),
            .FillColor2 = Color.FromArgb(20, 74, 150)
        }
        brand.Controls.Add(New Label With {
            .Text = "POS" & vbCrLf & "NHA HANG",
            .Font = New Font("Segoe UI", 26, FontStyle.Bold),
            .ForeColor = Color.White,
            .AutoSize = False,
            .Dock = DockStyle.Fill,
            .TextAlign = ContentAlignment.MiddleCenter,
            .BackColor = Color.Transparent
        })
        layout.Controls.Add(brand, 0, 0)

        ' --- Phai: khu dang nhap ---
        Dim right As New Panel With {.Dock = DockStyle.Fill, .BackColor = Color.White, .Padding = New Padding(45, 55, 45, 30)}

        Dim lblTitle As New Label With {
            .Text = "Dang nhap",
            .Font = New Font("Segoe UI", 18, FontStyle.Bold),
            .ForeColor = Color.FromArgb(40, 45, 55),
            .Dock = DockStyle.Top,
            .Height = 50
        }

        StyleInput(txtTenDN, "Ten dang nhap")
        StyleInput(txtMatKhau, "Mat khau")
        txtMatKhau.PasswordChar = "*"c

        Dim btn As New Guna2Button With {
            .Text = "DANG NHAP",
            .Dock = DockStyle.Top,
            .Height = 46,
            .BorderRadius = 10,
            .FillColor = Color.FromArgb(33, 105, 180),
            .Font = New Font("Segoe UI", 10.5F, FontStyle.Bold),
            .ForeColor = Color.White
        }
        btn.HoverState.FillColor = Color.FromArgb(25, 85, 150)
        AddHandler btn.Click, AddressOf btnDangNhap_Click
        Me.AcceptButton = btn

        lblLoi.ForeColor = Color.Firebrick
        lblLoi.Dock = DockStyle.Top
        lblLoi.Height = 26
        lblLoi.TextAlign = ContentAlignment.MiddleLeft

        ' Dock Top: them sau nam tren -> them theo thu tu nguoc
        right.Controls.Add(lblLoi)
        right.Controls.Add(btn)
        right.Controls.Add(Spacer(14))
        right.Controls.Add(txtMatKhau)
        right.Controls.Add(Spacer(14))
        right.Controls.Add(txtTenDN)
        right.Controls.Add(Spacer(10))
        right.Controls.Add(lblTitle)

        layout.Controls.Add(right, 1, 0)
        Me.Controls.Add(layout)
    End Sub

    Private Function Spacer(h As Integer) As Panel
        Return New Panel With {.Dock = DockStyle.Top, .Height = h, .BackColor = Color.White}
    End Function

    Private Sub StyleInput(t As Guna2TextBox, placeholder As String)
        t.Dock = DockStyle.Top
        t.Height = 44
        t.BorderRadius = 10
        t.PlaceholderText = placeholder
        t.Font = New Font("Segoe UI", 10.5F)
        t.BorderColor = Color.FromArgb(210, 215, 222)
        t.FillColor = Color.FromArgb(248, 249, 251)
        t.FocusedState.BorderColor = Color.FromArgb(33, 105, 180)
    End Sub

    Private Sub btnDangNhap_Click(sender As Object, e As EventArgs)
        lblLoi.Text = ""
        Try
            Dim nv = DangNhapDAL.KiemTra(txtTenDN.Text.Trim(), txtMatKhau.Text)
            If nv Is Nothing Then
                lblLoi.Text = "Sai tai khoan hoac mat khau"
                Return
            End If
            PhienLamViec.DangNhap(nv)
            NhatKy.Ghi("DANG_NHAP", Nothing, 0, "Dang nhap he thong")
            Dim fc As New FormChinh()
            fc.Show()
            Me.Hide()
        Catch ex As Exception
            lblLoi.Text = "Loi ket noi: " & ex.Message
        End Try
    End Sub

End Class
