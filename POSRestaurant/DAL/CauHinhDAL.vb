' ============================================================
' CauHinhDAL.vb  -  dat trong thu muc DAL
' Doc / cap nhat dong cau hinh quan (CauHinh chi co 1 dong).
' ============================================================

Imports System.Data

Public Class CauHinhDAL

    Public Shared Function LayCauHinh() As DataRow
        Dim dt = Db.GetTable(
            "SELECT TOP 1 MaCH, TenQuan, DiaChi, DienThoai, MaSoThue, LoaiHinhKinhDoanh, " &
            "ThueSuatMacDinh, PhanTramPhiPhucVu, SuDungBan, SuDungTuyChonMon " &
            "FROM CauHinh ORDER BY MaCH")
        If dt.Rows.Count = 0 Then Return Nothing
        Return dt.Rows(0)
    End Function

    Public Shared Function LuuCauHinh(maCH As Integer, tenQuan As String, diaChi As String,
                                      dienThoai As String, maSoThue As String, loaiHinh As String,
                                      thueMacDinh As Decimal, phanTramPhi As Decimal,
                                      suDungBan As Boolean, suDungTuyChon As Boolean) As Integer
        Dim sql =
            "UPDATE CauHinh SET TenQuan=@ten, DiaChi=@dc, DienThoai=@dt, MaSoThue=@mst, " &
            "LoaiHinhKinhDoanh=@loai, ThueSuatMacDinh=@thue, PhanTramPhiPhucVu=@phi, " &
            "SuDungBan=@sdb, SuDungTuyChonMon=@sdtc WHERE MaCH=@ma"
        Return Db.Execute(sql,
            Db.P("@ten", tenQuan),
            Db.P("@dc", If(String.IsNullOrWhiteSpace(diaChi), Nothing, diaChi)),
            Db.P("@dt", If(String.IsNullOrWhiteSpace(dienThoai), Nothing, dienThoai)),
            Db.P("@mst", If(String.IsNullOrWhiteSpace(maSoThue), Nothing, maSoThue)),
            Db.P("@loai", loaiHinh),
            Db.P("@thue", thueMacDinh),
            Db.P("@phi", phanTramPhi),
            Db.P("@sdb", suDungBan),
            Db.P("@sdtc", suDungTuyChon),
            Db.P("@ma", maCH))
    End Function

End Class
