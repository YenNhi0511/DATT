' ============================================================
' FormChinh.vb  -  thu muc Forms  (UI HIEN DAI - dashboard sidebar, Guna.UI2)
' Sidebar gradient + noi dung nhung form con vao panel (khong mo dialog).
' Yeu cau NuGet: Guna.UI2.WinForms
' ============================================================

Imports System.Drawing
Imports System.Windows.Forms
Imports Guna.UI2.WinForms

Public Class FormChinh
    Inherits Form

    Private ReadOnly pnlNoiDung As New Panel()
    Private _formHienTai As Form

    Public Sub New()
        Me.Text = "POS Nha hang"
        Me.ClientSize = New Size(1060, 650)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = Color.FromArgb(245, 247, 250)

        ' ===== Sidebar =====
        Dim sidebar As New Guna2GradientPanel With {
            .Dock = DockStyle.Left,
            .Width = 235,
            .FillColor = Color.FromArgb(33, 100, 175),
            .FillColor2 = Color.FromArgb(18, 66, 135)
        }

        Dim lblApp As New Label With {
            .Text = "POS NHA HANG",
            .Font = New Font("Segoe UI", 15, FontStyle.Bold),
            .ForeColor = Color.White,
            .Dock = DockStyle.Top,
            .Height = 72,
            .TextAlign = ContentAlignment.MiddleCenter,
            .BackColor = Color.Transparent
        }

        Dim flowNav As New FlowLayoutPanel With {
            .Dock = DockStyle.Fill,
            .FlowDirection = FlowDirection.TopDown,
            .WrapContents = False,
            .Padding = New Padding(14, 8, 14, 8),
            .BackColor = Color.Transparent
        }

        Dim btnThoat As New Guna2Button With {
            .Text = "Thoat",
            .Dock = DockStyle.Bottom,
            .Height = 44,
            .BorderRadius = 8,
            .FillColor = Color.FromArgb(200, 70, 70),
            .ForeColor = Color.White,
            .Font = New Font("Segoe UI", 10, FontStyle.Bold)
        }
        btnThoat.HoverState.FillColor = Color.FromArgb(175, 55, 55)
        AddHandler btnThoat.Click, Sub(s, e) Application.Exit()

        ' Them vao sidebar: Fill (flowNav) truoc, roi cac canh
        sidebar.Controls.Add(flowNav)
        sidebar.Controls.Add(lblApp)
        sidebar.Controls.Add(btnThoat)

        ' ===== Header =====
        Dim header As New Panel With {.Dock = DockStyle.Top, .Height = 58, .BackColor = Color.White}
        header.Controls.Add(New Label With {
            .Text = $"Xin chao {PhienLamViec.NguoiDung.HoTen}  ({PhienLamViec.NguoiDung.TenVaiTro})",
            .Font = New Font("Segoe UI", 11, FontStyle.Bold),
            .ForeColor = Color.FromArgb(40, 45, 55),
            .Dock = DockStyle.Right,
            .Width = 520,
            .TextAlign = ContentAlignment.MiddleRight,
            .Padding = New Padding(0, 0, 26, 0)
        })

        ' ===== Noi dung =====
        pnlNoiDung.Dock = DockStyle.Fill
        pnlNoiDung.BackColor = Color.FromArgb(245, 247, 250)

        ' ===== Build nav theo quyen =====
        Dim navs As New List(Of Tuple(Of String, Action))
        If PhienLamViec.CoQuyen("BAN_HANG") Then navs.Add(Tuple.Create("Ban hang", CType(Sub() MoTrong(New FormBanHang()), Action)))
        If PhienLamViec.CoQuyen("BEP_CAPNHAT") Then navs.Add(Tuple.Create("Man hinh bep", CType(Sub() MoTrong(New FormBep()), Action)))
        If PhienLamViec.CoQuyen("QL_THUCDON") Then navs.Add(Tuple.Create("Quan ly thuc don", CType(Sub() MoTrong(New FormQuanLyThucDon()), Action)))
        If PhienLamViec.CoQuyen("QL_BAN") Then navs.Add(Tuple.Create("Khu vuc & ban", CType(Sub() MoTrong(New FormQuanLyBan()), Action)))
        If PhienLamViec.CoQuyen("QL_NHANVIEN") Then navs.Add(Tuple.Create("Nhan vien", CType(Sub() MoTrong(New FormQuanLyNhanVien()), Action)))
        If PhienLamViec.CoQuyen("PHAN_QUYEN") Then navs.Add(Tuple.Create("Phan quyen", CType(Sub() MoTrong(New FormPhanQuyen()), Action)))
        If PhienLamViec.CoQuyen("CAU_HINH") Then navs.Add(Tuple.Create("Cau hinh quan", CType(Sub() MoTrong(New FormCauHinh()), Action)))
        If PhienLamViec.CoQuyen("XEM_BAOCAO") Then
            navs.Add(Tuple.Create("Bao cao doanh thu", CType(Sub() MoTrong(New FormBaoCao()), Action)))
            navs.Add(Tuple.Create("Nhat ky thao tac", CType(Sub() MoTrong(New FormNhatKy()), Action)))
        End If

        For Each n In navs
            flowNav.Controls.Add(TaoNutNav(n.Item1, n.Item2))
        Next

        ' Them vao form: Fill (noi dung) truoc, roi header, roi sidebar
        Me.Controls.Add(pnlNoiDung)
        Me.Controls.Add(header)
        Me.Controls.Add(sidebar)

        AddHandler Me.FormClosed, Sub(s, e) Application.Exit()

        ' Mo san form dau tien
        If navs.Count > 0 Then navs(0).Item2.Invoke()
    End Sub

    Private Function TaoNutNav(text As String, act As Action) As Guna2Button
        Dim b As New Guna2Button With {
            .Text = text,
            .Width = 205,
            .Height = 46,
            .BorderRadius = 8,
            .FillColor = Color.Transparent,
            .ForeColor = Color.White,
            .Font = New Font("Segoe UI", 10.5F),
            .Margin = New Padding(0, 4, 0, 0)
        }
        b.HoverState.FillColor = Color.FromArgb(60, 125, 195)
        b.HoverState.ForeColor = Color.White
        b.PressedColor = Color.FromArgb(45, 105, 175)
        AddHandler b.Click, Sub(s, e) act()
        Return b
    End Function

    ' Mo form con NHUNG vao khu noi dung (dashboard)
    Private Sub MoTrong(f As Form)
        If _formHienTai IsNot Nothing Then
            _formHienTai.Close()
            _formHienTai.Dispose()
        End If
        f.TopLevel = False
        f.FormBorderStyle = FormBorderStyle.None
        f.Dock = DockStyle.Fill
        Theme.ApDungChung(f)
        pnlNoiDung.Controls.Clear()
        pnlNoiDung.Controls.Add(f)
        f.Show()
        _formHienTai = f
    End Sub

End Class
