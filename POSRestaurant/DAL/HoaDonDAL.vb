' ============================================================
' HoaDonDAL.vb  -  dat trong thu muc DAL
' Doc du lieu hoa don day du de in phieu tinh tien.
' ============================================================

Imports System.Data

Public Class HoaDonDAL

    ' Thong tin quan (de in dau phieu)
    Public Shared Function LayCauHinhQuan() As DataRow
        Dim dt = Db.GetTable("SELECT TOP 1 TenQuan, DiaChi, DienThoai, MaSoThue FROM CauHinh")
        If dt.Rows.Count = 0 Then dt.Rows.Add()   ' tranh loi neu chua co cau hinh
        Return dt.Rows(0)
    End Function

    ' Header hoa don (kem ten ban + ten nhan vien)
    Public Shared Function LayHoaDon(maHD As Integer) As DataRow
        Dim sql =
            "SELECT hd.MaHD, b.TenBan, nv.HoTen, hd.ThoiGianThanhToan, hd.TrangThai, " &
            "       hd.TongTienHang, hd.TongTienThue, hd.PhiPhucVu, hd.GiamGia, " &
            "       hd.ThanhToan, hd.HinhThucThanhToan " &
            "FROM HoaDon hd " &
            "LEFT JOIN Ban b ON b.MaBan = hd.MaBan " &
            "LEFT JOIN NhanVien nv ON nv.MaNV = hd.MaNV " &
            "WHERE hd.MaHD = @hd"
        Dim dt = Db.GetTable(sql, Db.P("@hd", maHD))
        If dt.Rows.Count = 0 Then Return Nothing
        Return dt.Rows(0)
    End Function

    ' Cac dong mon (bo qua dong da huy)
    Public Shared Function LayChiTietDayDu(maHD As Integer) As DataTable
        Dim sql =
            "SELECT m.TenMon, ct.SoLuong, ct.DonGia, ct.ThueSuat, ct.ThanhTien, ct.TienThue " &
            "FROM ChiTietHoaDon ct JOIN MonAn m ON m.MaMon = ct.MaMon " &
            "WHERE ct.MaHD = @hd AND ct.DaHuy = 0 ORDER BY ct.MaCT"
        Return Db.GetTable(sql, Db.P("@hd", maHD))
    End Function

End Class
