' ============================================================
' TinhTienBLL.vb  -  dat trong thu muc BLL
' Cac quy tac tinh tien THUAN (khong dung CSDL, khong UI).
' Moi cong thuc tien bac trong he thong deu goi ve day -> 1 nguon su that.
' ============================================================

Public Class TinhTienBLL

    ' Thue suat hieu luc cho mot mon:
    '   - mon co thue suat rieng -> dung cua mon
    '   - mon de trong (NULL)    -> dung thue suat mac dinh cua quan
    Public Shared Function ThueSuatHieuLuc(thueSuatMon As Object, thueMacDinh As Decimal) As Decimal
        If thueSuatMon Is Nothing OrElse IsDBNull(thueSuatMon) Then Return thueMacDinh
        Return Convert.ToDecimal(thueSuatMon)
    End Function

    ' Thanh tien mot dong = don gia * so luong
    Public Shared Function ThanhTienDong(donGia As Decimal, soLuong As Integer) As Decimal
        Return donGia * soLuong
    End Function

    ' Tien thue mot dong = thanh tien * thue suat%  (lam tron ve dong)
    Public Shared Function TienThueDong(thanhTien As Decimal, thueSuat As Decimal) As Decimal
        Return Math.Round(thanhTien * thueSuat / 100D, 0)
    End Function

    ' Cong don ca hoa don: tra ve tong tien hang va tong tien thue
    Public Shared Sub TongHoaDon(lines As List(Of DongHoaDon),
                                 ByRef tongHang As Decimal, ByRef tongThue As Decimal)
        tongHang = 0D
        tongThue = 0D
        For Each d In lines
            tongHang += d.ThanhTien
            tongThue += d.TienThue
        Next
    End Sub

    ' Phi phuc vu = tong tien hang * phan tram%  (lam tron ve dong)
    Public Shared Function PhiPhucVu(tongHang As Decimal, phanTram As Decimal) As Decimal
        Return Math.Round(tongHang * phanTram / 100D, 0)
    End Function

    ' Tong thanh toan = hang + phi + thue - giam  (khong bao gio am)
    Public Shared Function TongThanhToan(tongHang As Decimal, phiPhucVu As Decimal,
                                         tongThue As Decimal, giamGia As Decimal) As Decimal
        Dim t = tongHang + phiPhucVu + tongThue - giamGia
        If t < 0D Then t = 0D
        Return t
    End Function

End Class
