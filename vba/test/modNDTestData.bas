Attribute VB_Name = "modNDTestData"
Option Explicit

' Generated from shevchenko.js 4.0.3 (MIT). See LICENSE-upstream.txt.
' ASCII-only source containing compressed, embedded data.
Public Function ND_EncodedTestData() As String
    Dim buffer As String
    Dim position As Long
    buffer = String$(61908&, " ")
    position = 1
    modNDTestDataFill001 buffer, position
    modNDTestDataFill002 buffer, position
    modNDTestDataFill003 buffer, position
    modNDTestDataFill004 buffer, position
    modNDTestDataFill005 buffer, position
    ND_EncodedTestData = buffer
End Function

