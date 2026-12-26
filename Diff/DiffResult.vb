Public Class DiffResult
    Public ReadOnly Commun As New List(Of String)
    Public ReadOnly PartielF1 As New List(Of String)
    Public ReadOnly PartielF2 As New List(Of String)
    Public ReadOnly PresentF1AbsentF2 As New List(Of String)
    Public ReadOnly PresentF2AbsentF1 As New List(Of String)
    Public ReadOnly DoublonsF1 As New List(Of String)
    Public ReadOnly DoublonsF2 As New List(Of String)
    Public ReadOnly DoublonsF1Positions As New List(Of Integer)
    Public ReadOnly DoublonsF2Positions As New List(Of Integer)
End Class