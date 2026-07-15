' ============================================================
' XuatHoaDon.vb  -  dat trong thu muc Helpers
' Dung ClosedXML dung phieu tinh tien (.xlsx) tu du lieu hoa don.
' ============================================================

Imports System.Data
Imports ClosedXML.Excel

Public Class XuatHoaDon

    ' Doi gia tri co the NULL thanh chuoi an toan
    Private Shared Function Chuoi(o As Object) As String
        If o Is Nothing OrElse IsDBNull(o) Then Return ""
        Return o.ToString()
    End Function

    Public Shared Sub XuatPhieuExcel(maHD As Integer, duongDan As String)
        Dim ch = HoaDonDAL.LayCauHinhQuan()
        Dim hd = HoaDonDAL.LayHoaDon(maHD)
        If hd Is Nothing Then Throw New Exception("Khong tim thay hoa don.")
        Dim ct = HoaDonDAL.LayChiTietDayDu(maHD)
        Dim thueMuc = BanHangDAL.LayThueTheoMuc(maHD)

        Using wb As New XLWorkbook()
            Dim ws = wb.Worksheets.Add("PhieuTinhTien")
            ws.Column(1).Width = 5
            ws.Column(2).Width = 30
            ws.Column(3).Width = 6
            ws.Column(4).Width = 15
            ws.Column(5).Width = 16

            Dim r As Integer = 1

            ' --- Dau phieu: thong tin quan ---
            ws.Cell(r, 1).Value = Chuoi(ch("TenQuan"))
            DongGiua(ws, r, True, 16) : r += 1
            If Chuoi(ch("DiaChi")) <> "" Then
                ws.Cell(r, 1).Value = "DC: " & Chuoi(ch("DiaChi"))
                DongGiua(ws, r, False, 10) : r += 1
            End If
            Dim lienHe = ""
            If Chuoi(ch("DienThoai")) <> "" Then lienHe = "DT: " & Chuoi(ch("DienThoai"))
            If Chuoi(ch("MaSoThue")) <> "" Then lienHe &= If(lienHe = "", "", "    ") & "MST: " & Chuoi(ch("MaSoThue"))
            If lienHe <> "" Then
                ws.Cell(r, 1).Value = lienHe
                DongGiua(ws, r, False, 10) : r += 1
            End If

            r += 1
            ws.Cell(r, 1).Value = "PHIEU TINH TIEN"
            DongGiua(ws, r, True, 14) : r += 1
            ws.Cell(r, 1).Value = "(Phieu tam tinh - khong phai hoa don GTGT)"
            DongGiua(ws, r, False, 9) : r += 2

            ' --- Thong tin hoa don ---
            ws.Cell(r, 1).Value = "So HD: " & Chuoi(hd("MaHD"))
            ws.Cell(r, 4).Value = "Ban: " & Chuoi(hd("TenBan"))
            r += 1
            Dim gio = If(IsDBNull(hd("ThoiGianThanhToan")), DateTime.Now, Convert.ToDateTime(hd("ThoiGianThanhToan")))
            ws.Cell(r, 1).Value = "Gio: " & gio.ToString("dd/MM/yyyy HH:mm")
            ws.Cell(r, 4).Value = "Thu ngan: " & Chuoi(hd("HoTen"))
            r += 2

            ' --- Bang mon ---
            ws.Cell(r, 1).Value = "STT"
            ws.Cell(r, 2).Value = "Ten mon"
            ws.Cell(r, 3).Value = "SL"
            ws.Cell(r, 4).Value = "Don gia"
            ws.Cell(r, 5).Value = "Thanh tien"
            ws.Range(r, 1, r, 5).Style.Font.Bold = True
            ws.Range(r, 1, r, 5).Style.Border.BottomBorder = XLBorderStyleValues.Thin
            r += 1

            Dim stt As Integer = 1
            For Each row As DataRow In ct.Rows
                ws.Cell(r, 1).Value = stt
                ws.Cell(r, 2).Value = Chuoi(row("TenMon"))
                ws.Cell(r, 3).Value = Convert.ToInt32(row("SoLuong"))
                ws.Cell(r, 4).Value = Convert.ToDecimal(row("DonGia"))
                ws.Cell(r, 5).Value = Convert.ToDecimal(row("ThanhTien"))
                ws.Cell(r, 4).Style.NumberFormat.Format = "#,##0"
                ws.Cell(r, 5).Style.NumberFormat.Format = "#,##0"
                stt += 1
                r += 1
            Next

            ws.Range(r, 1, r, 5).Style.Border.TopBorder = XLBorderStyleValues.Thin
            r += 1

            ' --- Tong ket (nhan o cot 4, so o cot 5) ---
            DongTong(ws, r, "Cong tien hang:", Convert.ToDecimal(hd("TongTienHang")), False) : r += 1
            For Each tr As DataRow In thueMuc.Rows
                Dim ts = Convert.ToDecimal(tr("ThueSuat"))
                DongTong(ws, r, $"Thue {ts:0.##}%:", Convert.ToDecimal(tr("TienThue")), False) : r += 1
            Next
            If Convert.ToDecimal(hd("PhiPhucVu")) > 0 Then
                DongTong(ws, r, "Phi phuc vu:", Convert.ToDecimal(hd("PhiPhucVu")), False) : r += 1
            End If
            If Convert.ToDecimal(hd("GiamGia")) > 0 Then
                DongTong(ws, r, "Giam gia:", -Convert.ToDecimal(hd("GiamGia")), False) : r += 1
            End If
            DongTong(ws, r, "TONG THANH TOAN:", Convert.ToDecimal(hd("ThanhToan")), True) : r += 1

            ws.Cell(r, 4).Value = "Hinh thuc:"
            ws.Cell(r, 4).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right
            ws.Cell(r, 5).Value = Chuoi(hd("HinhThucThanhToan"))
            r += 2

            ws.Cell(r, 1).Value = "Cam on quy khach va hen gap lai!"
            DongGiua(ws, r, False, 10)

            wb.SaveAs(duongDan)
        End Using
    End Sub

    ' Gom 5 cot lai, canh giua, dat font
    Private Shared Sub DongGiua(ws As IXLWorksheet, r As Integer, dam As Boolean, co As Double)
        ws.Range(r, 1, r, 5).Merge()
        ws.Cell(r, 1).Style.Font.Bold = dam
        ws.Cell(r, 1).Style.Font.FontSize = co
        ws.Cell(r, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center
    End Sub

    ' Mot dong tong ket: nhan canh phai (cot 4), so tien (cot 5)
    Private Shared Sub DongTong(ws As IXLWorksheet, r As Integer, nhan As String, giaTri As Decimal, dam As Boolean)
        ws.Cell(r, 4).Value = nhan
        ws.Cell(r, 4).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right
        ws.Cell(r, 5).Value = giaTri
        ws.Cell(r, 5).Style.NumberFormat.Format = "#,##0"
        If dam Then
            ws.Cell(r, 4).Style.Font.Bold = True
            ws.Cell(r, 5).Style.Font.Bold = True
            ws.Cell(r, 4).Style.Font.FontSize = 12
            ws.Cell(r, 5).Style.Font.FontSize = 12
        End If
    End Sub

End Class
