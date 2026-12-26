Imports Excel = Microsoft.Office.Interop.Excel
Imports System.Runtime.InteropServices

Public Class ExcelApplicationManager
    Implements IDisposable

    Public ReadOnly App As Excel.Application

    Public Sub New()
        App = New Excel.Application()

        App.Visible = False
        App.DisplayAlerts = False
        App.ScreenUpdating = False
    End Sub

    Public Sub Dispose() Implements IDisposable.Dispose
        Try
            App.Quit()
        Finally
            Marshal.FinalReleaseComObject(App)
        End Try
    End Sub

End Class