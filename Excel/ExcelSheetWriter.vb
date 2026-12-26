Imports Excel = Microsoft.Office.Interop.Excel

Public Class ExcelSheetWriter

    Public Shared Sub WriteTable(
        sheet As Excel.Worksheet,
        data(,) As String
    )

        ' ✅ RESET TOTAL de la feuille
        sheet.Cells.Clear()
        sheet.Cells.ClearFormats()

        ' data est 0-based
        Dim rows As Integer = data.GetUpperBound(0) + 1
        Dim cols As Integer = data.GetUpperBound(1) + 1

        ' Tableau COM 1-based pour Excel
        Dim output(rows, cols) As Object

        ' Copie 0-based -> 1-based
        For r = 0 To rows - 1
            For c = 0 To cols - 1
                output(r, c) = data(r, c)
            Next
        Next

        sheet.Range(
            sheet.Cells(1, 1),
            sheet.Cells(rows, cols)
        ).Value2 = output

        sheet.Columns.AutoFit()
    End Sub

End Class