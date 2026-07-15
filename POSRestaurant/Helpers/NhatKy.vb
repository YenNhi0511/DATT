' ============================================================
' NhatKy.vb  -  dat trong thu muc Helpers
' Ghi nhat ky thao tac. Lay nguoi dung tu PhienLamViec.
' Loi khi ghi log KHONG duoc lam gian doan nghiep vu chinh.
' ============================================================

Imports System.Data
Imports Microsoft.Data.SqlClient

Public Class NhatKy

    ' Ghi log doc lap (tu mo ket noi). Nuot loi.
    '   maThamChieu = 0 nghia la khong co (ghi NULL)
    Public Shared Sub Ghi(hanhDong As String, bangLienQuan As String,
                          maThamChieu As Integer, noiDung As String)
        Try
            Db.Execute(
                "INSERT INTO NhatKyThaoTac(MaNV, HanhDong, BangLienQuan, MaThamChieu, NoiDung) " &
                "VALUES(@nv, @hd, @bang, @ref, @nd)",
                Db.P("@nv", MaNVHienTai()),
                Db.P("@hd", hanhDong),
                Db.P("@bang", If(String.IsNullOrEmpty(bangLienQuan), Nothing, bangLienQuan)),
                Db.P("@ref", If(maThamChieu = 0, Nothing, CObj(maThamChieu))),
                Db.P("@nd", noiDung))
        Catch
            ' Bo qua loi ghi log
        End Try
    End Sub

    ' Ghi log trong cung mot transaction voi thao tac (atomic - cung commit/rollback)
    Public Shared Sub GhiTrongGiaoDich(cn As SqlConnection, tran As SqlTransaction,
                                       hanhDong As String, bangLienQuan As String,
                                       maThamChieu As Integer, noiDung As String)
        Using c As New SqlCommand(
            "INSERT INTO NhatKyThaoTac(MaNV, HanhDong, BangLienQuan, MaThamChieu, NoiDung) " &
            "VALUES(@nv, @hd, @bang, @ref, @nd)", cn, tran)
            c.Parameters.AddWithValue("@nv", If(MaNVHienTai(), CObj(DBNull.Value)))
            c.Parameters.AddWithValue("@hd", hanhDong)
            c.Parameters.AddWithValue("@bang", If(String.IsNullOrEmpty(bangLienQuan), CObj(DBNull.Value), bangLienQuan))
            c.Parameters.AddWithValue("@ref", If(maThamChieu = 0, CObj(DBNull.Value), CObj(maThamChieu)))
            c.Parameters.AddWithValue("@nd", If(noiDung Is Nothing, CObj(DBNull.Value), noiDung))
            c.ExecuteNonQuery()
        End Using
    End Sub

    ' Doc nhat ky trong khoang ngay (kem ten nhan vien)
    Public Shared Function LayNhatKy(tu As DateTime, den As DateTime) As DataTable
        Dim sql =
            "SELECT nk.ThoiGian, nv.HoTen, nk.HanhDong, nk.BangLienQuan, nk.MaThamChieu, nk.NoiDung " &
            "FROM NhatKyThaoTac nk LEFT JOIN NhanVien nv ON nv.MaNV = nk.MaNV " &
            "WHERE nk.ThoiGian >= @tu AND nk.ThoiGian < @den " &
            "ORDER BY nk.ThoiGian DESC"
        Return Db.GetTable(sql, Db.P("@tu", tu), Db.P("@den", den))
    End Function

    ' Ma nhan vien dang dang nhap (Nothing neu chua dang nhap)
    Private Shared Function MaNVHienTai() As Object
        If PhienLamViec.NguoiDung Is Nothing Then Return Nothing
        Return PhienLamViec.NguoiDung.MaNV
    End Function

End Class
