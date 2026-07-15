' ============================================================
' BanDAL.vb  -  dat trong thu muc DAL
' Truy van + them/sua/xoa khu vuc & ban.
' ============================================================

Imports System.Data

Public Class BanDAL

    ' Danh sach ban (kem ten khu vuc) de do len luoi
    Public Shared Function LayDanhSachBan() As DataTable
        Dim sql =
            "SELECT b.MaBan, b.TenBan, b.MaKhuVuc, kv.TenKhuVuc, b.SoCho, b.TrangThai " &
            "FROM Ban b LEFT JOIN KhuVuc kv ON kv.MaKhuVuc = b.MaKhuVuc " &
            "ORDER BY b.MaBan"
        Return Db.GetTable(sql)
    End Function

    ' Danh sach khu vuc (cho ComboBox)
    Public Shared Function LayKhuVuc() As DataTable
        Return Db.GetTable("SELECT MaKhuVuc, TenKhuVuc FROM KhuVuc ORDER BY TenKhuVuc")
    End Function

    ' Them khu vuc moi
    Public Shared Function ThemKhuVuc(tenKhuVuc As String) As Integer
        Return Db.Execute("INSERT INTO KhuVuc(TenKhuVuc) VALUES(@ten)", Db.P("@ten", tenKhuVuc))
    End Function

    ' Them ban. maKhuVuc/soCho = Nothing nghia la NULL.
    Public Shared Function ThemBan(tenBan As String, maKhuVuc As Object, soCho As Object,
                                   trangThai As String) As Integer
        Dim sql = "INSERT INTO Ban(TenBan, MaKhuVuc, SoCho, TrangThai) VALUES(@ten, @kv, @cho, @tt)"
        Return Db.Execute(sql,
            Db.P("@ten", tenBan), Db.P("@kv", maKhuVuc),
            Db.P("@cho", soCho), Db.P("@tt", trangThai))
    End Function

    ' Cap nhat ban
    Public Shared Function SuaBan(maBan As Integer, tenBan As String, maKhuVuc As Object,
                                  soCho As Object, trangThai As String) As Integer
        Dim sql = "UPDATE Ban SET TenBan=@ten, MaKhuVuc=@kv, SoCho=@cho, TrangThai=@tt WHERE MaBan=@ma"
        Return Db.Execute(sql,
            Db.P("@ten", tenBan), Db.P("@kv", maKhuVuc), Db.P("@cho", soCho),
            Db.P("@tt", trangThai), Db.P("@ma", maBan))
    End Function

    ' Xoa ban (co the bi chan neu ban da dung trong hoa don - khoa ngoai)
    Public Shared Function XoaBan(maBan As Integer) As Integer
        Return Db.Execute("DELETE FROM Ban WHERE MaBan=@ma", Db.P("@ma", maBan))
    End Function

End Class
