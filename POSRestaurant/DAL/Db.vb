' ============================================================
' Lop ket noi CSDL dung chung (DAL)  -  dat trong thu muc DAL
' Dung ADO.NET + SQL Server. Moi man hinh goi qua lop nay,
' khong man hinh nao tu mo ket noi rieng.
'
' YEU CAU:
'  1) Da khai bao connectionStrings name="QuanLyNhaHang" trong App.config
'  2) Da Add Reference: System.Configuration  (.NET Framework)
'  3) Neu dung .NET 8: cai NuGet "Microsoft.Data.SqlClient" va doi
'     "Imports System.Data.SqlClient" thanh "Imports Microsoft.Data.SqlClient"
' ============================================================

Imports System.Data
Imports Microsoft.Data.SqlClient
Imports System.Configuration

Public Class Db

    ' Lay chuoi ket noi tu App.config mot lan
    Private Shared ReadOnly ConnStr As String =
        ConfigurationManager.ConnectionStrings("QuanLyNhaHang").ConnectionString

    ' --- SELECT: tra ve DataTable (de binding vao DataGridView/ComboBox) ---
    Public Shared Function GetTable(sql As String, ParamArray params As SqlParameter()) As DataTable
        Using cn As New SqlConnection(ConnStr)
            Using cmd As New SqlCommand(sql, cn)
                If params IsNot Nothing Then cmd.Parameters.AddRange(params)
                Using da As New SqlDataAdapter(cmd)
                    Dim dt As New DataTable()
                    da.Fill(dt)
                    Return dt
                End Using
            End Using
        End Using
    End Function

    ' --- INSERT/UPDATE/DELETE: tra ve so dong bi anh huong ---
    Public Shared Function Execute(sql As String, ParamArray params As SqlParameter()) As Integer
        Using cn As New SqlConnection(ConnStr)
            Using cmd As New SqlCommand(sql, cn)
                If params IsNot Nothing Then cmd.Parameters.AddRange(params)
                cn.Open()
                Return cmd.ExecuteNonQuery()
            End Using
        End Using
    End Function

    ' --- Lay 1 gia tri (vd: dem so dong, lay ID vua tao bang SELECT SCOPE_IDENTITY()) ---
    Public Shared Function ExecuteScalar(sql As String, ParamArray params As SqlParameter()) As Object
        Using cn As New SqlConnection(ConnStr)
            Using cmd As New SqlCommand(sql, cn)
                If params IsNot Nothing Then cmd.Parameters.AddRange(params)
                cn.Open()
                Return cmd.ExecuteScalar()
            End Using
        End Using
    End Function

    ' --- Tao SqlParameter cho gon (tu dong doi Nothing thanh DBNull) ---
    '   Vi du: Db.Execute("INSERT INTO MonAn(TenMon, DonGia) VALUES(@ten, @gia)",
    '                      Db.P("@ten", "Pho bo"), Db.P("@gia", 50000))
    Public Shared Function P(name As String, value As Object) As SqlParameter
        Return New SqlParameter(name, If(value, DBNull.Value))
    End Function

    ' --- Chay nhieu lenh trong 1 TRANSACTION (toan ven du lieu) ---
    '   Dung khi mot thao tac ghi nhieu bang, vd luu HoaDon + ChiTietHoaDon,
    '   hoac import thuc don hang loat. Tat ca thanh cong, hoac roll back het.
    '   Vi du:
    '     Db.RunTransaction(Sub(cn, tran)
    '         Dim cmd1 As New SqlCommand("INSERT ... HoaDon ...", cn, tran)
    '         cmd1.ExecuteNonQuery()
    '         Dim cmd2 As New SqlCommand("INSERT ... ChiTietHoaDon ...", cn, tran)
    '         cmd2.ExecuteNonQuery()
    '     End Sub)
    Public Shared Sub RunTransaction(work As Action(Of SqlConnection, SqlTransaction))
        Using cn As New SqlConnection(ConnStr)
            cn.Open()
            Using tran = cn.BeginTransaction()
                Try
                    work(cn, tran)
                    tran.Commit()
                Catch
                    tran.Rollback()
                    Throw   ' nem lai loi de tang tren xu ly/bao nguoi dung
                End Try
            End Using
        End Using
    End Sub

End Class
