' ============================================================
' DangNhapDAL.vb  -  thu muc DAL  (BAN CAP NHAT - bam BCrypt)
' Truy van dang nhap va lay quyen. Xac thuc qua MatKhauHelper.
' ============================================================

Imports System.Data

' Thong tin nhan vien tra ve sau khi dang nhap
Public Class NhanVienInfo
    Public Property MaNV As Integer
    Public Property HoTen As String
    Public Property MaVaiTro As Integer
    Public Property TenVaiTro As String
End Class

Public Class DangNhapDAL

    ' Kiem tra dang nhap. Tra ve NhanVienInfo neu dung, Nothing neu sai.
    Public Shared Function KiemTra(tenDangNhap As String, matKhau As String) As NhanVienInfo
        ' Lay nhan vien theo ten dang nhap (KHONG loc mat khau o SQL, vi hash
        ' BCrypt khong the so sanh truc tiep trong cau truy van).
        Dim sql =
            "SELECT nv.MaNV, nv.HoTen, nv.MaVaiTro, vt.TenVaiTro, nv.MatKhau " &
            "FROM NhanVien nv " &
            "JOIN VaiTro vt ON vt.MaVaiTro = nv.MaVaiTro " &
            "WHERE nv.TenDangNhap = @tenDN AND nv.DangHoatDong = 1"
        Dim dt = Db.GetTable(sql, Db.P("@tenDN", tenDangNhap))
        If dt.Rows.Count = 0 Then Return Nothing

        Dim r = dt.Rows(0)
        Dim luuTru = r("MatKhau").ToString()

        ' Doi chieu mat khau (ho tro ca du lieu cu dang thuong)
        If Not MatKhauHelper.XacThuc(matKhau, luuTru) Then Return Nothing

        ' Neu mat khau con dang thuong -> nang cap len bam BCrypt (1 lan, am tham)
        If Not MatKhauHelper.LaBam(luuTru) Then
            Try
                Db.Execute("UPDATE NhanVien SET MatKhau=@mk WHERE MaNV=@ma",
                           Db.P("@mk", MatKhauHelper.Bam(matKhau)),
                           Db.P("@ma", Convert.ToInt32(r("MaNV"))))
            Catch
                ' Loi nang cap khong duoc chan dang nhap
            End Try
        End If

        Return New NhanVienInfo With {
            .MaNV = Convert.ToInt32(r("MaNV")),
            .HoTen = r("HoTen").ToString(),
            .MaVaiTro = Convert.ToInt32(r("MaVaiTro")),
            .TenVaiTro = r("TenVaiTro").ToString()
        }
    End Function

    ' Lay danh sach ma chuc nang (quyen) cua mot vai tro
    Public Shared Function LayQuyen(maVaiTro As Integer) As List(Of String)
        Dim sql = "SELECT MaChucNang FROM VaiTro_ChucNang WHERE MaVaiTro = @maVT"
        Dim dt = Db.GetTable(sql, Db.P("@maVT", maVaiTro))
        Dim ds As New List(Of String)
        For Each row As DataRow In dt.Rows
            ds.Add(row("MaChucNang").ToString())
        Next
        Return ds
    End Function

End Class
