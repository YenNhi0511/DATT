' ============================================================
' ThucDonDAL.vb  -  thu muc DAL  (BAN CAP NHAT - them Import Excel)
' Truy van + them/sua/xoa mon, va import hang loat trong transaction.
' ============================================================

Imports System.Data
Imports Microsoft.Data.SqlClient

' Dong du lieu doc tu Excel khi import
Public Class MonImport
    Public Property TenMon As String
    Public Property TenNhom As String
    Public Property DonGia As Decimal
    Public Property DonViTinh As String
    Public Property ThueSuat As Object   ' Nothing = NULL (dung mac dinh)
End Class

Public Class ThucDonDAL

    ' Danh sach mon (kem ten nhom) de do len luoi
    Public Shared Function LayDanhSachMon() As DataTable
        Dim sql =
            "SELECT m.MaMon, m.TenMon, m.MaNhom, nm.TenNhom, m.DonGia, " &
            "       m.DonViTinh, m.ThueSuat, m.DangBan " &
            "FROM MonAn m LEFT JOIN NhomMon nm ON nm.MaNhom = m.MaNhom " &
            "ORDER BY m.MaMon"
        Return Db.GetTable(sql)
    End Function

    ' Danh sach nhom mon (cho ComboBox)
    Public Shared Function LayNhomMon() As DataTable
        Return Db.GetTable("SELECT MaNhom, TenNhom FROM NhomMon ORDER BY TenNhom")
    End Function

    ' Them mon moi. thueSuat = Nothing nghia la NULL (dung thue mac dinh).
    Public Shared Function ThemMon(tenMon As String, maNhom As Integer, donGia As Decimal,
                                   donViTinh As String, thueSuat As Object,
                                   dangBan As Boolean) As Integer
        Dim sql =
            "INSERT INTO MonAn(TenMon, MaNhom, DonGia, DonViTinh, ThueSuat, DangBan) " &
            "VALUES(@ten, @nhom, @gia, @dvt, @thue, @ban)"
        Return Db.Execute(sql,
            Db.P("@ten", tenMon), Db.P("@nhom", maNhom), Db.P("@gia", donGia),
            Db.P("@dvt", donViTinh), Db.P("@thue", thueSuat), Db.P("@ban", dangBan))
    End Function

    ' Cap nhat mon
    Public Shared Function SuaMon(maMon As Integer, tenMon As String, maNhom As Integer,
                                  donGia As Decimal, donViTinh As String, thueSuat As Object,
                                  dangBan As Boolean) As Integer
        Dim sql =
            "UPDATE MonAn SET TenMon=@ten, MaNhom=@nhom, DonGia=@gia, " &
            "DonViTinh=@dvt, ThueSuat=@thue, DangBan=@ban WHERE MaMon=@ma"
        Return Db.Execute(sql,
            Db.P("@ten", tenMon), Db.P("@nhom", maNhom), Db.P("@gia", donGia),
            Db.P("@dvt", donViTinh), Db.P("@thue", thueSuat), Db.P("@ban", dangBan),
            Db.P("@ma", maMon))
    End Function

    ' Xoa mon (co the bi chan neu mon da dung trong hoa don - khoa ngoai)
    Public Shared Function XoaMon(maMon As Integer) As Integer
        Return Db.Execute("DELETE FROM MonAn WHERE MaMon=@ma", Db.P("@ma", maMon))
    End Function

    ' Import hang loat tu Excel. Tat ca trong MOT transaction (loi -> roll back het).
    ' Nhom mon khong co se duoc tu dong tao moi.
    Public Shared Function ImportMon(ds As List(Of MonImport)) As Integer
        Dim soDong As Integer = 0
        Db.RunTransaction(
            Sub(cn, tran)
                ' Cache ten nhom -> ma nhom de khong tra cuu lap lai
                Dim cacheNhom As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
                For Each m In ds
                    Dim maNhom As Integer = LayHoacTaoNhom(cn, tran, m.TenNhom, cacheNhom)
                    Using cmd As New SqlCommand(
                        "INSERT INTO MonAn(TenMon, MaNhom, DonGia, DonViTinh, ThueSuat, DangBan) " &
                        "VALUES(@ten, @nhom, @gia, @dvt, @thue, 1)", cn, tran)
                        cmd.Parameters.AddWithValue("@ten", m.TenMon)
                        cmd.Parameters.AddWithValue("@nhom", maNhom)
                        cmd.Parameters.AddWithValue("@gia", m.DonGia)
                        cmd.Parameters.AddWithValue("@dvt", If(String.IsNullOrWhiteSpace(m.DonViTinh), "Phan", m.DonViTinh))
                        cmd.Parameters.AddWithValue("@thue", If(m.ThueSuat, CObj(DBNull.Value)))
                        cmd.ExecuteNonQuery()
                    End Using
                    soDong += 1
                Next
            End Sub)
        Return soDong
    End Function

    ' Tim nhom theo ten; khong co thi tao moi (trong cung transaction)
    Private Shared Function LayHoacTaoNhom(cn As SqlConnection, tran As SqlTransaction,
                                           tenNhom As String,
                                           cache As Dictionary(Of String, Integer)) As Integer
        Dim ten = If(String.IsNullOrWhiteSpace(tenNhom), "Chua phan loai", tenNhom.Trim())
        If cache.ContainsKey(ten) Then Return cache(ten)

        Using cmd As New SqlCommand("SELECT MaNhom FROM NhomMon WHERE TenNhom=@ten", cn, tran)
            cmd.Parameters.AddWithValue("@ten", ten)
            Dim kq = cmd.ExecuteScalar()
            If kq IsNot Nothing Then
                Dim ma = Convert.ToInt32(kq)
                cache(ten) = ma
                Return ma
            End If
        End Using

        ' Chua co -> tao moi
        Using cmd As New SqlCommand(
            "INSERT INTO NhomMon(TenNhom) VALUES(@ten); SELECT CAST(SCOPE_IDENTITY() AS INT);", cn, tran)
            cmd.Parameters.AddWithValue("@ten", ten)
            Dim maMoi = Convert.ToInt32(cmd.ExecuteScalar())
            cache(ten) = maMoi
            Return maMoi
        End Using
    End Function

End Class
