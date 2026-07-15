' ============================================================
' ThanhToanBLL.vb  -  dat trong thu muc BLL
' Dieu phoi nghiep vu man hinh thanh toan.
' Cong thuc phi/tong deu goi ve TinhTienBLL; persist o DAL.
' ============================================================
Imports System.Data

Public Class ThanhToanBLL

    ' --- Truy van: uy quyen cho DAL ---
    Public Shared Function LayPhanTramPhiPhucVu() As Decimal
        Return BanHangDAL.LayPhanTramPhiPhucVu()
    End Function

    Public Shared Function LayThueTheoMuc(maHD As Integer) As DataTable
        Return BanHangDAL.LayThueTheoMuc(maHD)
    End Function

    ' --- Tinh toan: goi ve TinhTienBLL ---
    Public Shared Function PhiMacDinh(tongHang As Decimal, phanTram As Decimal) As Decimal
        Return TinhTienBLL.PhiPhucVu(tongHang, phanTram)
    End Function

    Public Shared Function TongThanhToan(tongHang As Decimal, phi As Decimal,
                                         tongThue As Decimal, giam As Decimal) As Decimal
        Return TinhTienBLL.TongThanhToan(tongHang, phi, tongThue, giam)
    End Function

    ' --- Nghiep vu: chot thanh toan (giao DAL ghi xuong, co ghi nhat ky) ---
    Public Shared Sub ThanhToan(maHD As Integer, maBan As Integer, tongHang As Decimal,
                                phiPhucVu As Decimal, giamGia As Decimal, tongThue As Decimal,
                                thanhToan As Decimal, hinhThuc As String)
        BanHangDAL.ThanhToan(maHD, maBan, tongHang, phiPhucVu, giamGia, tongThue, thanhToan, hinhThuc)
    End Sub

End Class
