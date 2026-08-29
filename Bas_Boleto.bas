Attribute VB_Name = "Bas_Boleto"
Public Function FCalcModulo10(ByVal sNumber As String) As Integer
       Dim tmpTotal As Integer
       Dim i As Integer, f As Byte, tmpStr As String
       Dim mdNums() As Integer
       
On Error GoTo errFcalModulo10

       For i = 1 To Len(sNumber)
           f = f + 1
           If f = 2 Then
              tmpStr = CInt(Mid$(sNumber, i, 1)) * 2
              If Len(tmpStr) > 1 Then
                 tmpTotal = tmpTotal + CInt(Mid$(tmpStr, 1, 1)) + CInt(Mid$(tmpStr, 2, 1))
              Else
                 tmpTotal = tmpTotal + CInt(tmpStr)
              End If
              tmpStr = ""
              f = 0
           Else
              tmpTotal = tmpTotal + CInt(Mid$(sNumber, i, 1))
           End If
       Next i
       If Right$(CStr(tmpTotal), 1) = "0" Then
          tmpTotal = 0
       Else
          tmpTotal = ((tmpTotal + 10) - CInt(Right$(CStr(tmpTotal), 1))) - tmpTotal
       End If
       FCalcModulo10 = tmpTotal
       Exit Function
       
errFcalModulo10:
        FCalcModulo10 = 0
End Function

