Attribute VB_Name = "modNDDataBlob"
Option Explicit

' Generated from shevchenko.js 4.0.3 (MIT). See LICENSE-upstream.txt.
' ASCII-only source containing compressed, embedded data.
Public Function ND_EncodedData() As String
    Dim buffer As String
    Dim position As Long
    buffer = String$(64188&, " ")
    position = 1
    modNDDataBlobFill001 buffer, position
    modNDDataBlobFill002 buffer, position
    modNDDataBlobFill003 buffer, position
    modNDDataBlobFill004 buffer, position
    modNDDataBlobFill005 buffer, position
    ND_EncodedData = buffer
End Function

