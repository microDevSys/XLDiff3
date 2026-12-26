Option Strict Off
Imports Excel = Microsoft.Office.Interop.Excel

Public Class ExcelComparerWithColor

    Public Shared Function CompareAndColor(
        sheet1 As Excel.Worksheet,
        sheet2 As Excel.Worksheet,
        ignoreHeader As Boolean
    ) As DiffResult

        Dim result As New DiffResult

        Dim data1 = ExcelSheetReader.ReadSheet(sheet1)
        Dim data2 = ExcelSheetReader.ReadSheet(sheet2)

        Dim indexF2 As New Dictionary(Of String, Integer)
        Dim treatedF2(data2.GetUpperBound(0)) As Boolean

        '--- Indexation file2 sur colonne clé (colonne A = index 0)
        ' ✅ Index 0 = en-tête, donc commencer à 1
        For r = If(ignoreHeader, 0, 1) To data2.GetUpperBound(0)
            Dim key = data2(r, 0)  ' ✅ Colonne A = index 0
            If String.IsNullOrWhiteSpace(key) Then Continue For

            If indexF2.ContainsKey(key) Then
                result.DoublonsF2.Add(key)
                result.DoublonsF2Positions.Add(r)
            Else
                indexF2.Add(key, r)
            End If
        Next

        '--- Indexation file1 sur colonne clé (colonne A = index 0) pour détecter doublons
        Dim indexF1 As New Dictionary(Of String, Integer)
        For r = If(ignoreHeader, 0, 1) To data1.GetUpperBound(0)
            Dim key = data1(r, 0)  ' ✅ Colonne A = index 0
            If String.IsNullOrWhiteSpace(key) Then Continue For

            If indexF1.ContainsKey(key) Then
                result.DoublonsF1.Add(key)
                result.DoublonsF1Positions.Add(r)
            Else
                indexF1.Add(key, r)
            End If
        Next

        '--- Comparaison file1 → file2
        For r1 = If(ignoreHeader, 0, 1) To data1.GetUpperBound(0)

            Dim key = data1(r1, 0)  ' ✅ Colonne A = index 0
            If String.IsNullOrWhiteSpace(key) Then Continue For

            If indexF2.ContainsKey(key) Then
                Dim r2 = indexF2(key)
                treatedF2(r2) = True

                Dim allEqual = True

                '--- Colorer uniquement les colonnes réellement présentes dans chaque fichier
                For c = 0 To data1.GetUpperBound(1) - 1
                    Dim v1 = data1(r1, c)
                    Dim v2 = If(c <= data2.GetUpperBound(1), data2(r2, c), Nothing)

                    Dim cell1 = sheet1.Cells(r1 + 1, c + 1)

                    If v1 = v2 Then
                        cell1.Interior.Color = ColorTranslator.ToOle(Color.MediumSpringGreen)
                    Else
                        cell1.Interior.Color = ColorTranslator.ToOle(Color.Orange)
                        allEqual = False
                    End If
                Next

                For c = 0 To data2.GetUpperBound(1) - 1
                    Dim v1 = If(c <= data1.GetUpperBound(1), data1(r1, c), Nothing)
                    Dim v2 = data2(r2, c)

                    Dim cell2 = sheet2.Cells(r2 + 1, c + 1)

                    If v1 = v2 Then
                        cell2.Interior.Color = ColorTranslator.ToOle(Color.MediumSpringGreen)
                    Else
                        cell2.Interior.Color = ColorTranslator.ToOle(Color.Orange)
                        allEqual = False
                    End If
                Next

                If allEqual Then
                    result.Commun.Add(key)
                Else
                    result.PartielF1.Add(key)
                    result.PartielF2.Add(key)
                End If

            Else
                '--- Présent file1 uniquement - ✅ Colorer uniquement la largeur du tableau
                Dim cols1 = data1.GetUpperBound(1)
                sheet1.Range(sheet1.Cells(r1 + 1, 1), sheet1.Cells(r1 + 1, cols1)).Interior.Color = ColorTranslator.ToOle(Color.CornflowerBlue)
                result.PresentF1AbsentF2.Add(key)
            End If
        Next

        '--- Présent file2 uniquement - ✅ Colorer uniquement la largeur du tableau
        For r2 = If(ignoreHeader, 0, 1) To data2.GetUpperBound(0)
            If Not treatedF2(r2) Then
                Dim key = data2(r2, 0)  ' ✅ Colonne A = index 0
                If String.IsNullOrWhiteSpace(key) Then Continue For

                Dim cols2 = data2.GetUpperBound(1)
                sheet2.Range(sheet2.Cells(r2 + 1, 1), sheet2.Cells(r2 + 1, cols2)).Interior.Color = ColorTranslator.ToOle(Color.Yellow)
                result.PresentF2AbsentF1.Add(key)
            End If
        Next

        '--- Coloration des doublons (colonne A uniquement) - À LA FIN
        For Each r In result.DoublonsF1Positions
            sheet1.Cells(r + 1, 1).Interior.Color = ColorTranslator.ToOle(Color.Gray)
        Next

        For Each r In result.DoublonsF2Positions
            sheet2.Cells(r + 1, 1).Interior.Color = ColorTranslator.ToOle(Color.Gray)
        Next

        Return result

    End Function

End Class