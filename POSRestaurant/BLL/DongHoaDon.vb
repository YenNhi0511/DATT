' ============================================================
' DongHoaDon.vb  -  dat trong thu muc BLL
' Mo hinh mot dong hoa don (giu trong bo nho khi goi mon).
' Cong thuc tinh nam o TinhTienBLL (khong de logic trong model).
' ============================================================

Public Class DongHoaDon
    Public Property MaMon As Integer
    Public Property TenMon As String
    Public Property DonGia As Decimal
    Public Property SoLuong As Integer
    Public Property ThueSuat As Decimal   ' da chot luc them mon

    Public ReadOnly Property ThanhTien As Decimal
        Get
            Return TinhTienBLL.ThanhTienDong(DonGia, SoLuong)
        End Get
    End Property

    Public ReadOnly Property TienThue As Decimal
        Get
            Return TinhTienBLL.TienThueDong(ThanhTien, ThueSuat)
        End Get
    End Property
End Class
