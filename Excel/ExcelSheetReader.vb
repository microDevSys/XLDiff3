Imports System.IO
Imports Excel = Microsoft.Office.Interop.Excel

Public Class ExcelSheetReader

    ' ---------------------------------------------------------
    '  LECTURE D’UN FICHIER EXCEL
    ' ---------------------------------------------------------
    Public Shared Function ReadSheet(sheet As Excel.Worksheet) As String(,)
        Dim used = sheet.UsedRange
        If used Is Nothing OrElse (used.Count = 1 AndAlso used.Value2 Is Nothing) Then
            Throw New Exception("La feuille Excel est vide.")
        End If

        Dim raw = CType(used.Value2, Object(,))
        Dim rows = raw.GetLength(0)
        Dim cols = raw.GetLength(1)

        ' ✅ tableau 1-based, aligné Excel
        Dim result(rows, cols) As String

        For r = 1 To rows
            For c = 1 To cols
                If raw(r, c) IsNot Nothing Then
                    Dim value As String = raw(r, c).ToString()

                    ' ✅ Colonne A uniquement → suppression des espaces
                    If c = 1 Then
                        value = value.Trim()
                        ' 👉 si tu veux supprimer TOUS les espaces :
                        ' value = value.Replace(" ", "").Trim()
                    End If

                    result(r - 1, c - 1) = value
                End If
            Next
        Next

        Return result
    End Function

    ' ---------------------------------------------------------
    '  LECTURE D’UN FICHIER CSV AVEC DÉTECTION DU SÉPARATEUR
    ' ---------------------------------------------------------
    Public Shared Function ReadCsv(path As String) As String(,)
        If Not File.Exists(path) Then
            Throw New FileNotFoundException("Fichier CSV introuvable : " & path)
        End If

        Dim lines = File.ReadAllLines(path, Encoding.UTF8)

        If lines.Length = 0 Then
            Throw New Exception("Le fichier CSV est vide.")
        End If

        ' Détection automatique du séparateur
        Dim sep As Char = DetectSeparator(lines(0))

        Dim rows = lines.Length
        Dim cols = lines(0).Split(sep).Length

        Dim result(rows - 1, cols - 1) As String

        For r = 0 To rows - 1
            Dim parts = lines(r).Split(sep)

            For c = 0 To parts.Length - 1
                Dim value = parts(c).Trim()

                ' Nettoyage colonne A
                If c = 0 Then
                    value = value.Trim()
                End If

                result(r, c) = value
            Next
        Next

        Return result
    End Function


    ' ---------------------------------------------------------
    '  DÉTECTION DU SÉPARATEUR CSV
    ' ---------------------------------------------------------
    Private Shared Function DetectSeparator(line As String) As Char
        Dim countComma = line.Count(Function(ch) ch = ","c)
        Dim countSemicolon = line.Count(Function(ch) ch = ";"c)

        If countSemicolon > countComma Then
            Return ";"c
        Else
            Return ","c
        End If
    End Function
    ' ---------------------------------------------------------
    '  Sélection automatique de la méthode de lecture selon l’extension du fichier
    ' ---------------------------------------------------------
    Public Shared Function ReadFileAuto(file As String, excelApp As Excel.Application) As String(,)
        Dim ext = Path.GetExtension(file).ToLower()

        Select Case ext
            Case ".csv"
                Return ReadCsv(file)

            Case ".xls", ".xlsx", ".xlsm"
                ' Ouverture temporaire du fichier Excel
                Dim wb = excelApp.Workbooks.Open(file)
                Dim sheet = CType(wb.Worksheets(1), Excel.Worksheet)
                Dim data = ReadSheet(sheet)
                wb.Close(False)
                Return data

            Case Else
                Throw New Exception("Extension non supportée : " & ext)
        End Select
    End Function


End Class