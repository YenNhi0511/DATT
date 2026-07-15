' ============================================================
' ThongKeDAL.vb  -  dat trong thu muc DAL
' Bao cao doanh thu theo khoang ngay (chi tinh hoa don DaThanhToan).
' ============================================================

Imports System.Data

Public Class ThongKeDAL

    ' Tong hop: so hoa don + cac tong tien
    Public Shared Function DoanhThuTongHop(tu As DateTime, den As DateTime) As DataRow
        Dim sql =
            "SELECT COUNT(*) AS SoHoaDon, " &
            "ISNULL(SUM(TongTienHang),0) AS TongTienHang, " &
            "ISNULL(SUM(TongTienThue),0) AS TongThue, " &
            "ISNULL(SUM(PhiPhucVu),0)   AS TongPhi, " &
            "ISNULL(SUM(GiamGia),0)     AS TongGiam, " &
            "ISNULL(SUM(ThanhToan),0)   AS TongDoanhThu " &
            "FROM HoaDon " &
            "WHERE TrangThai=N'DaThanhToan' " &
            "AND ThoiGianThanhToan >= @tu AND ThoiGianThanhToan < @den"
        Dim dt = Db.GetTable(sql, Db.P("@tu", tu), Db.P("@den", den))
        Return dt.Rows(0)
    End Function

    ' Danh sach hoa don trong khoang
    Public Shared Function DanhSachHoaDon(tu As DateTime, den As DateTime) As DataTable
        Dim sql =
            "SELECT hd.MaHD, hd.ThoiGianThanhToan, b.TenBan, nv.HoTen, " &
            "hd.ThanhToan, hd.HinhThucThanhToan " &
            "FROM HoaDon hd " &
            "LEFT JOIN Ban b ON b.MaBan=hd.MaBan " &
            "LEFT JOIN NhanVien nv ON nv.MaNV=hd.MaNV " &
            "WHERE hd.TrangThai=N'DaThanhToan' " &
            "AND hd.ThoiGianThanhToan >= @tu AND hd.ThoiGianThanhToan < @den " &
            "ORDER BY hd.ThoiGianThanhToan DESC"
        Return Db.GetTable(sql, Db.P("@tu", tu), Db.P("@den", den))
    End Function

    ' Mon ban chay (theo so luong)
    Public Shared Function MonBanChay(tu As DateTime, den As DateTime) As DataTable
        Dim sql =
            "SELECT m.TenMon, SUM(ct.SoLuong) AS SoLuong, SUM(ct.ThanhTien) AS DoanhThu " &
            "FROM ChiTietHoaDon ct " &
            "JOIN HoaDon hd ON hd.MaHD=ct.MaHD " &
            "JOIN MonAn m ON m.MaMon=ct.MaMon " &
            "WHERE ct.DaHuy=0 AND hd.TrangThai=N'DaThanhToan' " &
            "AND hd.ThoiGianThanhToan >= @tu AND hd.ThoiGianThanhToan < @den " &
            "GROUP BY m.TenMon ORDER BY SUM(ct.SoLuong) DESC"
        Return Db.GetTable(sql, Db.P("@tu", tu), Db.P("@den", den))
    End Function

End Class
