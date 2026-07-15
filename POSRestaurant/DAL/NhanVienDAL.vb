' ============================================================
' NhanVienDAL.vb  -  thu muc DAL  (BAN CAP NHAT - bam BCrypt khi luu mat khau)
' Quan ly nhan vien (CRUD) + doi mat khau + lay vai tro.
' ============================================================

Imports System.Data

Public Class NhanVienDAL

    ' Danh sach nhan vien (khong lay mat khau de an toan)
    Public Shared Function LayDanhSach() As DataTable
        Dim sql =
            "SELECT nv.MaNV, nv.HoTen, nv.TenDangNhap, nv.MaVaiTro, vt.TenVaiTro, nv.DangHoatDong " &
            "FROM NhanVien nv JOIN VaiTro vt ON vt.MaVaiTro = nv.MaVaiTro " &
            "ORDER BY nv.MaNV"
        Return Db.GetTable(sql)
    End Function

    ' Vai tro (cho ComboBox)
    Public Shared Function LayVaiTro() As DataTable
        Return Db.GetTable("SELECT MaVaiTro, TenVaiTro FROM VaiTro ORDER BY TenVaiTro")
    End Function

    ' Them nhan vien moi - mat khau duoc BAM truoc khi luu
    Public Shared Function ThemNhanVien(hoTen As String, maVaiTro As Integer, tenDangNhap As String,
                                        matKhau As String, dangHoatDong As Boolean) As Integer
        Dim sql =
            "INSERT INTO NhanVien(HoTen, MaVaiTro, TenDangNhap, MatKhau, DangHoatDong) " &
            "VALUES(@ht, @vt, @tdn, @mk, @hd)"
        Return Db.Execute(sql,
            Db.P("@ht", hoTen), Db.P("@vt", maVaiTro), Db.P("@tdn", tenDangNhap),
            Db.P("@mk", MatKhauHelper.Bam(matKhau)), Db.P("@hd", dangHoatDong))
    End Function

    ' Cap nhat thong tin (khong dong toi mat khau)
    Public Shared Function SuaNhanVien(maNV As Integer, hoTen As String, maVaiTro As Integer,
                                       tenDangNhap As String, dangHoatDong As Boolean) As Integer
        Dim sql =
            "UPDATE NhanVien SET HoTen=@ht, MaVaiTro=@vt, TenDangNhap=@tdn, DangHoatDong=@hd " &
            "WHERE MaNV=@ma"
        Return Db.Execute(sql,
            Db.P("@ht", hoTen), Db.P("@vt", maVaiTro), Db.P("@tdn", tenDangNhap),
            Db.P("@hd", dangHoatDong), Db.P("@ma", maNV))
    End Function

    ' Doi mat khau - BAM truoc khi luu
    Public Shared Function DoiMatKhau(maNV As Integer, matKhau As String) As Integer
        Return Db.Execute("UPDATE NhanVien SET MatKhau=@mk WHERE MaNV=@ma",
                          Db.P("@mk", MatKhauHelper.Bam(matKhau)), Db.P("@ma", maNV))
    End Function

    ' Xoa (thuong bi chan boi khoa ngoai neu nhan vien da co hoa don/nhat ky)
    Public Shared Function XoaNhanVien(maNV As Integer) As Integer
        Return Db.Execute("DELETE FROM NhanVien WHERE MaNV=@ma", Db.P("@ma", maNV))
    End Function

End Class
