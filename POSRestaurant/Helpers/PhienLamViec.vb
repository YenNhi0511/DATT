' ============================================================
' PhienLamViec.vb  -  dat trong thu muc Helpers
' Luu nguoi dung dang dang nhap + danh sach quyen, dung chung toan app.
' Moi noi nhay cam goi PhienLamViec.CoQuyen("MA_CHUC_NANG") de an/hien nut.
' ============================================================

Public Class PhienLamViec

    ' Nguoi dung hien tai (Nothing neu chua dang nhap)
    Public Shared Property NguoiDung As NhanVienInfo

    ' Danh sach ma quyen cua nguoi dung hien tai
    Private Shared _quyen As New List(Of String)

    ' Goi sau khi dang nhap thanh cong: nap nguoi dung + quyen
    Public Shared Sub DangNhap(nv As NhanVienInfo)
        NguoiDung = nv
        _quyen = DangNhapDAL.LayQuyen(nv.MaVaiTro)
    End Sub

    ' Kiem tra nguoi dung hien tai co quyen hay khong
    Public Shared Function CoQuyen(maChucNang As String) As Boolean
        Return _quyen.Contains(maChucNang)
    End Function

    ' Dang xuat: xoa phien
    Public Shared Sub DangXuat()
        NguoiDung = Nothing
        _quyen.Clear()
    End Sub

End Class
