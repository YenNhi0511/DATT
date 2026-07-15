' ============================================================
' BepDAL.vb  -  dat trong thu muc DAL
' Lay danh sach mon can che bien + cap nhat trang thai che bien.
' ============================================================

Imports System.Data

Public Class BepDAL

    ' Cac mon thuoc hoa don dang phuc vu, chua phuc vu xong, chua bi huy.
    ' Sap xep theo gio goi (cu truoc) de bep lam lan luot.
    Public Shared Function LayMonCanCheBien() As DataTable
        Dim sql =
            "SELECT ct.MaCT, b.TenBan, m.TenMon, ct.SoLuong, ct.ThoiGianGoi, ct.TrangThaiCheBien " &
            "FROM ChiTietHoaDon ct " &
            "JOIN HoaDon hd ON hd.MaHD = ct.MaHD " &
            "JOIN MonAn m ON m.MaMon = ct.MaMon " &
            "LEFT JOIN Ban b ON b.MaBan = hd.MaBan " &
            "WHERE ct.DaHuy = 0 AND hd.TrangThai = N'DangPhucVu' " &
            "      AND ct.TrangThaiCheBien <> N'DaPhucVu' " &
            "ORDER BY ct.ThoiGianGoi"
        Return Db.GetTable(sql)
    End Function

    ' Cap nhat trang thai che bien cua mot dong mon
    Public Shared Function CapNhatTrangThai(maCT As Integer, trangThai As String) As Integer
        Return Db.Execute("UPDATE ChiTietHoaDon SET TrangThaiCheBien=@tt WHERE MaCT=@ma",
                          Db.P("@tt", trangThai), Db.P("@ma", maCT))
    End Function

End Class
