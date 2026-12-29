VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TestSerializableMock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Mode As Long
Public Payload As Variant
Public ReenterIndent As Long
Public ElemCount As Long
Public ErrCode As Long

Public Function ToSerializable() As Variant
    Dim i As Long
    Dim j As Long
    '
    Select Case Mode
        Case 0 'Return Payload (scalar or object)
            If IsObject(Payload) Then
                Set ToSerializable = Payload
            Else
                ToSerializable = Payload
            End If
        Case 1 'Re-enter LibJSON.Serialize inside ToSerializable (Issue #2)
            Dim vArr As Variant
            vArr = Array(1, 2)
            ToSerializable = LibJSON.Serialize(vArr, indentSpaces:=ReenterIndent)
        Case 2 'Return 1D typed Long() array (Issue #3)
            Dim arr1D() As Long
            ReDim arr1D(0 To ElemCount - 1)
            For i = 0 To ElemCount - 1
                arr1D(i) = i + 1
            Next i
            ToSerializable = arr1D
        Case 3 'Return 2D typed Long(,) array (Issue #3)
            Dim arr2D(1 To 2, 1 To 3) As Long
            For i = 1 To 2
                For j = 1 To 3
                    arr2D(i, j) = (i - 1) * 3 + j
                Next j
            Next i
            ToSerializable = arr2D
        Case 4 'Raise runtime error inside ToSerializable (Issue #6)
            Err.Raise IIf(ErrCode <> 0, ErrCode, 9999), "TestSerializableMock", "Boom inside ToSerializable"
        Case 5 'Circular self-reference
            Set ToSerializable = Me
    End Select
End Function
