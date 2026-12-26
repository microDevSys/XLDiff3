Imports System.Runtime.InteropServices

Public Module ComRelease
    Public Sub Release(ByRef o As Object)
        If o IsNot Nothing Then
            Marshal.FinalReleaseComObject(o)
            o = Nothing
        End If
    End Sub
End Module