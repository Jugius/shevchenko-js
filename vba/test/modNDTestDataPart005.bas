Attribute VB_Name = "modNDTestDataPart005"
Option Explicit

' Generated data chunk (MIT). Do not edit.
Public Sub modNDTestDataFill005(ByRef buffer As String, ByRef position As Long)
    PutChunk buffer, position, "AIgPAIJeAIcPAIJcAIcPAIJaAIFvVYMPAIC2AIcNAIBWAAAFgGUAgzoJgDYAhQ0AglIAhQ0AglAAhQ0Agk4AgeFOgQ0AgEwAhQsAgkoAg2BThEoAgw0AhEoAgw0AhEoAgw0AgUoAgD8Agw0AgkoAgwsAgEoAgRBSg5UIgYEIgDQAiREAglIAiREAglYAiREAgVoAgBABhxEAgF4AiQ8AgGIAgX8EgRULgRwAg8QCgDkDiRMA"
    PutChunk buffer, position, "gmYAixMAgmgAixMAgmoAgacEhxMAgLgBixEAgG4AgT8CgdsAgWgAhg0Agk8AhQ0AgkkAgU4CgQ0AgDIAicdSgjYAiREAgjoAiREAgj4AieNRgEIAh88FgXEEgUQAgM8AiRMAhOIAiRMAglkAixMAglsAh/cFgRMAguIAiREAgG4AgYdVgyAKgWoAiA8AgmYAhw8AgmIAhw8Agl4AAAWGDwCAqAGHDQCAVgA="
End Sub

Private Sub PutChunk(ByRef buffer As String, ByRef position As Long, ByVal chunk As String)
    Mid$(buffer, position, Len(chunk)) = chunk
    position = position + Len(chunk)
End Sub

