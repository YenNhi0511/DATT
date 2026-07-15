' ============================================================
' BanHangDAL.vb  -  dat trong thu muc DAL
' Phuc vu man hinh ban hang: lay mon/ban, mo hoa don, luu hoa don.
' ============================================================

Imports System.Data
Imports Microsoft.Data.SqlClient

' Luu y: mo hinh DongHoaDon va moi cong thuc tinh tien da chuyen sang lop BLL.
' DAL chi con truy cap du lieu, nhan tong da tinh san roi ghi xuong.

Public Class BanHangDAL

    ' Mon dang ban (de chon)
    Public Shared Function LayMonDeBan() As DataTable
        Return Db.GetTable("SELECT MaMon, TenMon, DonGia, ThueSuat FROM MonAn WHERE DangBan=1 ORDER BY TenMon")
    End Function

    ' Thue suat mac dinh tu cau hinh
    Public Shared Function LayThueMacDinh() As Decimal
        Dim o = Db.ExecuteScalar("SELECT TOP 1 ThueSuatMacDinh FROM CauHinh")
        If o Is Nothing Then Return 8
        Return Convert.ToDecimal(o)
    End Function

    ' Danh sach ban + trang thai
    Public Shared Function LayBan() As DataTable
        Return Db.GetTable("SELECT MaBan, TenBan, TrangThai FROM Ban ORDER BY MaBan")
    End Function

    ' Tra ve MaHD cua hoa don dang mo (DangPhucVu) cua ban, hoac 0 neu chua co
    Public Shared Function LayHoaDonMo(maBan As Integer) As Integer
        Dim o = Db.ExecuteScalar(
            "SELECT MaHD FROM HoaDon WHERE MaBan=@b AND TrangThai=N'DangPhucVu'",
            Db.P("@b", maBan))
        If o Is Nothing Then Return 0
        Return Convert.ToInt32(o)
    End Function

    ' Lay chi tiet cac mon cua mot hoa don (de tiep tuc goi them)
    Public Shared Function LayChiTiet(maHD As Integer) As DataTable
        Dim sql =
            "SELECT ct.MaMon, m.TenMon, ct.SoLuong, ct.DonGia, ct.ThueSuat " &
            "FROM ChiTietHoaDon ct JOIN MonAn m ON m.MaMon=ct.MaMon " &
            "WHERE ct.MaHD=@hd"
        Return Db.GetTable(sql, Db.P("@hd", maHD))
    End Function

    ' Luu hoa don (tao moi neu ban chua co don mo; cap nhat neu da co).
    ' Tong da duoc BLL tinh san va truyen vao -> DAL chi ghi xuong.
    ' Tat ca trong MOT transaction. Tra ve MaHD.
    Public Shared Function LuuHoaDon(maBan As Integer, maNV As Integer, loaiDon As String,
                                     lines As List(Of DongHoaDon),
                                     tongHang As Decimal, tongThue As Decimal, thanhToan As Decimal) As Integer
        Dim maHDOut As Integer = 0
        Db.RunTransaction(
            Sub(cn, tran)
                ' Tim hoa don dang mo cua ban
                Dim maHD As Integer = 0
                Using c As New SqlCommand(
                    "SELECT MaHD FROM HoaDon WHERE MaBan=@b AND TrangThai=N'DangPhucVu'", cn, tran)
                    c.Parameters.AddWithValue("@b", maBan)
                    Dim o = c.ExecuteScalar()
                    If o IsNot Nothing Then maHD = Convert.ToInt32(o)
                End Using

                If maHD = 0 Then
                    ' Tao hoa don moi
                    Using c As New SqlCommand(
                        "INSERT INTO HoaDon(MaBan, MaNV, LoaiDon, TrangThai, TongTienHang, TongTienThue, ThanhToan) " &
                        "VALUES(@b,@nv,@loai,N'DangPhucVu',@th,@thue,@tt); SELECT CAST(SCOPE_IDENTITY() AS INT);", cn, tran)
                        c.Parameters.AddWithValue("@b", maBan)
                        c.Parameters.AddWithValue("@nv", maNV)
                        c.Parameters.AddWithValue("@loai", loaiDon)
                        c.Parameters.AddWithValue("@th", tongHang)
                        c.Parameters.AddWithValue("@thue", tongThue)
                        c.Parameters.AddWithValue("@tt", thanhToan)
                        maHD = Convert.ToInt32(c.ExecuteScalar())
                    End Using
                Else
                    ' Cap nhat tong + xoa chi tiet cu (se chen lai theo cart hien tai)
                    Using c As New SqlCommand(
                        "UPDATE HoaDon SET TongTienHang=@th, TongTienThue=@thue, ThanhToan=@tt WHERE MaHD=@ma", cn, tran)
                        c.Parameters.AddWithValue("@th", tongHang)
                        c.Parameters.AddWithValue("@thue", tongThue)
                        c.Parameters.AddWithValue("@tt", thanhToan)
                        c.Parameters.AddWithValue("@ma", maHD)
                        c.ExecuteNonQuery()
                    End Using
                    Using c As New SqlCommand("DELETE FROM ChiTietHoaDon WHERE MaHD=@ma", cn, tran)
                        c.Parameters.AddWithValue("@ma", maHD)
                        c.ExecuteNonQuery()
                    End Using
                End If

                ' Chen chi tiet
                For Each d In lines
                    Using c As New SqlCommand(
                        "INSERT INTO ChiTietHoaDon(MaHD, MaMon, SoLuong, DonGia, ThueSuat, ThanhTien, TienThue) " &
                        "VALUES(@hd,@mon,@sl,@gia,@thue,@tt,@tienthue)", cn, tran)
                        c.Parameters.AddWithValue("@hd", maHD)
                        c.Parameters.AddWithValue("@mon", d.MaMon)
                        c.Parameters.AddWithValue("@sl", d.SoLuong)
                        c.Parameters.AddWithValue("@gia", d.DonGia)
                        c.Parameters.AddWithValue("@thue", d.ThueSuat)
                        c.Parameters.AddWithValue("@tt", d.ThanhTien)
                        c.Parameters.AddWithValue("@tienthue", d.TienThue)
                        c.ExecuteNonQuery()
                    End Using
                Next

                ' Ban -> dang phuc vu
                Using c As New SqlCommand("UPDATE Ban SET TrangThai=N'DangPhucVu' WHERE MaBan=@b", cn, tran)
                    c.Parameters.AddWithValue("@b", maBan)
                    c.ExecuteNonQuery()
                End Using

                ' Ghi nhat ky (cung transaction)
                NhatKy.GhiTrongGiaoDich(cn, tran, "LUU_HOADON", "HoaDon", maHD,
                                        $"Luu hoa don ban {maBan}, {lines.Count} dong")

                maHDOut = maHD
            End Sub)
        Return maHDOut
    End Function

    ' Phan tram phi phuc vu mac dinh (tu cau hinh)
    Public Shared Function LayPhanTramPhiPhucVu() As Decimal
        Dim o = Db.ExecuteScalar("SELECT TOP 1 PhanTramPhiPhucVu FROM CauHinh")
        If o Is Nothing Then Return 0
        Return Convert.ToDecimal(o)
    End Function

    ' Gom thue theo tung muc thue suat (de hien thi va bao cao)
    '   tra ve: ThueSuat | TienHang (tong thanh tien chua thue) | TienThue
    Public Shared Function LayThueTheoMuc(maHD As Integer) As DataTable
        Dim sql =
            "SELECT ThueSuat, SUM(ThanhTien) AS TienHang, SUM(TienThue) AS TienThue " &
            "FROM ChiTietHoaDon WHERE MaHD=@hd AND DaHuy=0 " &
            "GROUP BY ThueSuat ORDER BY ThueSuat"
        Return Db.GetTable(sql, Db.P("@hd", maHD))
    End Function

    ' Chot thanh toan: cap nhat hoa don + giai phong ban, trong MOT transaction
    Public Shared Sub ThanhToan(maHD As Integer, maBan As Integer,
                                tongHang As Decimal, phiPhucVu As Decimal, giamGia As Decimal,
                                tongThue As Decimal, thanhToan As Decimal, hinhThuc As String)
        Db.RunTransaction(
            Sub(cn, tran)
                Using c As New SqlCommand(
                    "UPDATE HoaDon SET TongTienHang=@hang, PhiPhucVu=@phi, GiamGia=@giam, " &
                    "TongTienThue=@thue, ThanhToan=@tt, HinhThucThanhToan=@ht, " &
                    "TrangThai=N'DaThanhToan', ThoiGianThanhToan=GETDATE() WHERE MaHD=@ma", cn, tran)
                    c.Parameters.AddWithValue("@hang", tongHang)
                    c.Parameters.AddWithValue("@phi", phiPhucVu)
                    c.Parameters.AddWithValue("@giam", giamGia)
                    c.Parameters.AddWithValue("@thue", tongThue)
                    c.Parameters.AddWithValue("@tt", thanhToan)
                    c.Parameters.AddWithValue("@ht", hinhThuc)
                    c.Parameters.AddWithValue("@ma", maHD)
                    c.ExecuteNonQuery()
                End Using

                ' Giai phong ban -> Trong
                If maBan > 0 Then
                    Using c As New SqlCommand("UPDATE Ban SET TrangThai=N'Trong' WHERE MaBan=@b", cn, tran)
                        c.Parameters.AddWithValue("@b", maBan)
                        c.ExecuteNonQuery()
                    End Using
                End If

                ' Ghi nhat ky (cung transaction)
                NhatKy.GhiTrongGiaoDich(cn, tran, "THANH_TOAN", "HoaDon", maHD,
                                        $"Thanh toan {thanhToan:#,##0} ({hinhThuc}), giam {giamGia:#,##0}")
            End Sub)
    End Sub

End Class
