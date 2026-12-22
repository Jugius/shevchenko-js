Attribute VB_Name = "modNDOverrides"
Option Explicit

' Optional linguistic corrections. Keep the generated upstream tables unchanged.
' Return True only when an explicit correction is applied.
Public Function ND_OverrideFamilyPart(ByVal originalWord As String, ByVal lowerWord As String, ByVal gender As Long, ByVal grammaticalCase As Long, ByRef result As String) As Boolean
    ' Picasso is indeclinable under Ukrainian orthography, section 140.
    If lowerWord = ND_U("043F 0456 043A 0430 0441 0441 043E") Then
        result = originalWord
        ND_OverrideFamilyPart = True
    End If
End Function
