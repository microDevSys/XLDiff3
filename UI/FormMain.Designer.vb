Imports Microsoft.Office.Interop

<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Class FormMain
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()> _
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        Try
            If disposing AndAlso components IsNot Nothing Then
                components.Dispose()
            End If
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        BtnCompare = New Button()
        HeaderCheck = New CheckBox()
        StatusForm = New StatusStrip()
        BottomLabel = New ToolStripStatusLabel()
        StatusForm.SuspendLayout()
        SuspendLayout()
        ' 
        ' BtnCompare
        ' 
        BtnCompare.Location = New Point(138, 15)
        BtnCompare.Name = "BtnCompare"
        BtnCompare.Size = New Size(75, 23)
        BtnCompare.TabIndex = 0
        BtnCompare.Text = "XLdiff3"
        BtnCompare.UseVisualStyleBackColor = True
        ' 
        ' HeaderCheck
        ' 
        HeaderCheck.AutoSize = True
        HeaderCheck.Checked = True
        HeaderCheck.CheckState = CheckState.Checked
        HeaderCheck.Location = New Point(31, 18)
        HeaderCheck.Name = "HeaderCheck"
        HeaderCheck.Size = New Size(64, 19)
        HeaderCheck.TabIndex = 1
        HeaderCheck.Text = "Header"
        HeaderCheck.UseVisualStyleBackColor = True
        ' 
        ' StatusForm
        ' 
        StatusForm.Items.AddRange(New ToolStripItem() {BottomLabel})
        StatusForm.Location = New Point(0, 43)
        StatusForm.Name = "StatusForm"
        StatusForm.Size = New Size(246, 22)
        StatusForm.TabIndex = 2
        StatusForm.Text = "StatusStrip1"
        ' 
        ' BottomLabel
        ' 
        BottomLabel.Name = "BottomLabel"
        BottomLabel.Size = New Size(113, 17)
        BottomLabel.Text = "Click to select 2 files"
        ' 
        ' FormMain
        ' 
        AutoScaleDimensions = New SizeF(7.0F, 15.0F)
        AutoScaleMode = AutoScaleMode.Font
        ClientSize = New Size(246, 65)
        Controls.Add(StatusForm)
        Controls.Add(HeaderCheck)
        Controls.Add(BtnCompare)
        Name = "FormMain"
        Text = "XLdiff v3.1"
        StatusForm.ResumeLayout(False)
        StatusForm.PerformLayout()
        ResumeLayout(False)
        PerformLayout()
    End Sub

    Private Sub BtnCompare_Click(sender As Object, e As EventArgs) Handles BtnCompare.Click

        Using excel = New ExcelApplicationManager()

            Dim file1 = SelectFile("Sélection du fichier 1")
            Dim file2 = SelectFile("Sélection du fichier 2")
            If file1 Is Nothing OrElse file2 Is Nothing Then Exit Sub

            '--- Classeur résultat
            Dim wbResult = excel.App.Workbooks.Add()

            '--- Lecture fichier 1 (Excel ou CSV)
            Dim sheetRes1 = CType(wbResult.Worksheets(1), Excel.Worksheet)
            sheetRes1.Name = "file1"

            Dim data1 = ExcelSheetReader.ReadFileAuto(file1, excel.App)
            ExcelSheetWriter.WriteTable(sheetRes1, data1)

            BottomLabel.Text = "file 1 loaded"
            '--- Lecture fichier 2 (Excel ou CSV)
            Dim sheetRes2 = CType(wbResult.Worksheets.Add(After:=sheetRes1), Excel.Worksheet)
            sheetRes2.Name = "file2"

            Dim data2 = ExcelSheetReader.ReadFileAuto(file2, excel.App)
            ExcelSheetWriter.WriteTable(sheetRes2, data2)

            BottomLabel.Text = "file 2 loaded"
            '--- Comparaison DANS le classeur résultat
            BottomLabel.Text = "processing in progress..."
            Dim diff = ExcelComparerWithColor.CompareAndColor(sheetRes1, sheetRes2, If(HeaderCheck.Checked, False, True))
            BottomLabel.Text = "Summary in progress..."
            '--- Feuille DIFF
            Dim sheetDiff = CType(wbResult.Worksheets.Add(After:=sheetRes2), Excel.Worksheet)
            sheetDiff.Name = "DIFF"
            ExcelReportWriter.WriteSummary(sheetDiff, diff)

            sheetRes1.Activate()

            '--- Sauvegarde
            If Not IO.Directory.Exists("C:\temp") Then
                IO.Directory.CreateDirectory("C:\temp")
            End If

            wbResult.SaveAs("C:\temp\diff.xlsx")
            wbResult.Close()
            BottomLabel.Text = "Well done!"

        End Using

        MessageBox.Show("Comparaison terminée")
        If IO.File.Exists("C:\Program Files (x86)\Microsoft Office\Office16\EXCEL.EXE") Then
            Process.Start("C:\Program Files (x86)\Microsoft Office\Office16\EXCEL.EXE", "c:\temp\diff.xlsx") '32bits
        Else
            Process.Start("C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE", "c:\temp\diff.xlsx") '64bits
        End If

    End Sub

    Private Function SelectFile(title As String) As String
        Using dlg As New OpenFileDialog()
            dlg.Filter = "Excel (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv"
            dlg.Title = title
            If dlg.ShowDialog() = DialogResult.OK Then
                Return dlg.FileName
            End If
        End Using
        Return Nothing
    End Function

    Friend WithEvents BtnCompare As Button
    Friend WithEvents HeaderCheck As CheckBox
    Friend WithEvents StatusForm As StatusStrip
    Friend WithEvents BottomLabel As ToolStripStatusLabel
End Class
