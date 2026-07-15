' ============================================================
' MatKhauHelper.vb  -  dat trong thu muc Helpers
' Bam va doi chieu mat khau bang BCrypt.
' Ho tro du lieu cu (mat khau dang thuong) de chuyen tiep muot.
' Yeu cau NuGet: BCrypt.Net-Next
' ============================================================

Public Class MatKhauHelper

    ' Bam mat khau (tao hash moi)
    Public Shared Function Bam(matKhau As String) As String
        Return BCrypt.Net.BCrypt.HashPassword(matKhau)
    End Function

    ' Doi chieu mat khau nhap voi gia tri luu tru.
    '  - Neu luu tru la hash BCrypt -> dung Verify
    '  - Neu la du lieu cu (dang thuong) -> so sanh truc tiep
    Public Shared Function XacThuc(matKhau As String, luuTru As String) As Boolean
        If String.IsNullOrEmpty(luuTru) Then Return False
        If LaBam(luuTru) Then
            Try
                Return BCrypt.Net.BCrypt.Verify(matKhau, luuTru)
            Catch
                Return False
            End Try
        Else
            Return matKhau = luuTru
        End If
    End Function

    ' Chuoi co phai hash BCrypt khong ($2a / $2b / $2y ...)
    Public Shared Function LaBam(s As String) As Boolean
        Return s IsNot Nothing AndAlso s.StartsWith("$2")
    End Function

End Class
