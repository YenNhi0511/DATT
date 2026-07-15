' ============================================================
' BanHangBLL.vb  -  dat trong thu muc BLL
' Dieu phoi nghiep vu man hinh ban hang.
' Form CHI goi class nay; tinh tong o BLL, persist o DAL.
' ============================================================
Imports System.Data

Public Class BanHangBLL

    ' --- Truy van: uy quyen cho DAL (BLL la cua ngo duy nhat cua Form) ---
    Public Shared Function LayThueMacDinh() As Decimal
        Return BanHangDAL.LayThueMacDinh()
    End Function

    Public Shared Function LayBan() As DataTable
        Return BanHangDAL.LayBan()
    End Function

    Public Shared Function LayMonDeBan() As DataTable
        Return BanHangDAL.LayMonDeBan()
    End Function

    Public Shared Function LayHoaDonMo(maBan As Integer) As Integer
        Return BanHangDAL.LayHoaDonMo(maBan)
    End Function

    Public Shared Function LayChiTiet(maHD As Integer) As DataTable
        Return BanHangDAL.LayChiTiet(maHD)
    End Function

    ' --- Nghiep vu ---

    ' Tao mot dong hoa don tu du lieu mon: ap dung quy tac thue hieu luc tai day
    ' (Form khong con tu xu ly "NULL thi lay mac dinh" nua.)
    Public Shared Function TaoDong(maMon As Integer, tenMon As String, donGia As Decimal,
                                   thueSuatMon As Object, thueMacDinh As Decimal) As DongHoaDon
        Return New DongHoaDon With {
            .MaMon = maMon,
            .TenMon = tenMon,
            .DonGia = donGia,
            .SoLuong = 1,
            .ThueSuat = TinhTienBLL.ThueSuatHieuLuc(thueSuatMon, thueMacDinh)
        }
    End Function

    ' Luu hoa don: BLL tinh tong roi giao DAL ghi xuong (DAL khong tu cong nua)
    Public Shared Function LuuHoaDon(maBan As Integer, maNV As Integer, loaiDon As String,
                                     lines As List(Of DongHoaDon)) As Integer
        If lines Is Nothing OrElse lines.Count = 0 Then
            Throw New ArgumentException("Hoa don phai co it nhat mot mon.")
        End If

        Dim tongHang As Decimal, tongThue As Decimal
        TinhTienBLL.TongHoaDon(lines, tongHang, tongThue)
        ' O buoc ban hang chua co phi phuc vu / giam gia -> thanh toan tam tinh
        Dim thanhToan As Decimal = tongHang + tongThue

        Return BanHangDAL.LuuHoaDon(maBan, maNV, loaiDon, lines, tongHang, tongThue, thanhToan)
    End Function

End Class
