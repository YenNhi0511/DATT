' ============================================================
' PhanQuyenDAL.vb  -  dat trong thu muc DAL
' Gan chuc nang cho vai tro (bang VaiTro_ChucNang).
' ============================================================

Imports System.Data
Imports Microsoft.Data.SqlClient

Public Class PhanQuyenDAL

    Public Shared Function LayVaiTro() As DataTable
        Return Db.GetTable("SELECT MaVaiTro, TenVaiTro FROM VaiTro ORDER BY MaVaiTro")
    End Function

    Public Shared Function LayChucNang() As DataTable
        Return Db.GetTable("SELECT MaChucNang, TenChucNang, Nhom FROM ChucNang ORDER BY Nhom, MaChucNang")
    End Function

    ' Cac ma chuc nang ma mot vai tro dang co
    Public Shared Function LayQuyenCuaVaiTro(maVaiTro As Integer) As List(Of String)
        Dim dt = Db.GetTable("SELECT MaChucNang FROM VaiTro_ChucNang WHERE MaVaiTro=@vt", Db.P("@vt", maVaiTro))
        Dim ds As New List(Of String)
        For Each r As DataRow In dt.Rows
            ds.Add(r("MaChucNang").ToString())
        Next
        Return ds
    End Function

    ' Luu lai toan bo quyen cua vai tro: xoa het roi chen lai (trong 1 transaction)
    Public Shared Sub LuuQuyen(maVaiTro As Integer, danhSachMa As List(Of String))
        Db.RunTransaction(
            Sub(cn, tran)
                Using c As New SqlCommand("DELETE FROM VaiTro_ChucNang WHERE MaVaiTro=@vt", cn, tran)
                    c.Parameters.AddWithValue("@vt", maVaiTro)
                    c.ExecuteNonQuery()
                End Using
                For Each ma In danhSachMa
                    Using c As New SqlCommand(
                        "INSERT INTO VaiTro_ChucNang(MaVaiTro, MaChucNang) VALUES(@vt, @cn)", cn, tran)
                        c.Parameters.AddWithValue("@vt", maVaiTro)
                        c.Parameters.AddWithValue("@cn", ma)
                        c.ExecuteNonQuery()
                    End Using
                Next
            End Sub)
    End Sub

End Class
