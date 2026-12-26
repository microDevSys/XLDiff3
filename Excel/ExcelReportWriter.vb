Option Strict Off
Imports Excel = Microsoft.Office.Interop.Excel
Imports System.Drawing

Public Class ExcelReportWriter

    Public Shared Sub WriteSummary(sheet As Excel.Worksheet, diff As DiffResult)
        sheet.Cells(1, 1) = "Common Lines/Lignes communes :"
        sheet.Cells(2, 1) = diff.Commun.Count

        sheet.Cells(3, 1) = "partially common lines/Lignes partiellements Communes :"
        sheet.Cells(4, 1) = diff.PartielF1.Count

        sheet.Cells(5, 1) = "rows in file1 not in file2/Lignes Présentent dans le fichier 1 absentent dans le fichier 2 :"
        sheet.Cells(6, 1) = diff.PresentF1AbsentF2.Count

        sheet.Cells(7, 1) = "rows in file2 not in file1/Lignes Présentent dans le fichier 2 absentent dans le fichier 1 :"
        sheet.Cells(8, 1) = diff.PresentF2AbsentF1.Count

        sheet.Cells(9, 1) = "Key duplicates in file1 / colonne A doublons fichier 1 :"
        sheet.Cells(10, 1) = diff.DoublonsF1.Count
        sheet.Cells(10, 1).Interior.Color = ColorTranslator.ToOle(Color.Gray)

        sheet.Cells(11, 1) = "Key duplicates in file2 / colonne A doublons fichier 2 :"
        sheet.Cells(12, 1) = diff.DoublonsF2.Count
        sheet.Cells(12, 1).Interior.Color = ColorTranslator.ToOle(Color.Gray)

        sheet.Cells(2, 1).Interior.Color = ColorTranslator.ToOle(Color.MediumSpringGreen)
        sheet.Cells(4, 1).Interior.Color = ColorTranslator.ToOle(Color.Orange)
        sheet.Cells(6, 1).Interior.Color = ColorTranslator.ToOle(Color.CornflowerBlue)
        sheet.Cells(8, 1).Interior.Color = ColorTranslator.ToOle(Color.Yellow)
    End Sub

End Class