Attribute VB_Name = "BasValidations"
Option Explicit

Rem *** VALIDA CPF
Public Function Is_CPF(CPF As String) As Boolean
       Dim Soma As Integer
       Dim Resto As Integer
       Dim i As Integer
       
       If Len(CPF) <> 11 Then
          Is_CPF = False
          Exit Function
       End If
       
       Soma = 0
       For i = 1 To 9
           Soma = Soma + Val(Mid$(CPF, i, 1)) * (11 - i)
       Next i
       Resto = 11 - (Soma - (Int(Soma / 11) * 11))
       If Resto = 10 Or Resto = 11 Then Resto = 0

       If Resto <> Val(Mid$(CPF, 10, 1)) Then
          Is_CPF = False
          Exit Function
       End If
       
       Soma = 0
       For i = 1 To 10
           Soma = Soma + Val(Mid$(CPF, i, 1)) * (12 - i)
       Next i
       Resto = 11 - (Soma - (Int(Soma / 11) * 11))
       If Resto = 10 Or Resto = 11 Then Resto = 0

       If Resto <> Val(Mid$(CPF, 11, 1)) Then
          Is_CPF = False
          Exit Function
       End If
       Is_CPF = True
End Function
Rem ***

Rem *** VALIDA CNPJ
Public Function Is_CNPJ(ByVal pCNPJ As String) As Boolean
       Dim conta As Integer, Soma As Long, Passo As Integer
       Dim Digito1 As Integer, Digito2 As Integer, Flag As Integer
    
       Is_CNPJ = False: pCNPJ = Trim(pCNPJ)
    
       If Len(pCNPJ) <> 14 Then Exit Function
       For Passo = 5 To 6
           Soma = 0
           Flag = Passo
           For conta = 1 To Passo + 7
               Soma = Soma + (Val(Mid(pCNPJ, conta, 1)) * Flag)
               Flag = IIf(Flag > 2, Flag - 1, 9)
           Next
           Soma = Soma Mod 11
           If Passo = 5 Then Digito1 = IIf(Soma > 1, 11 - Soma, 0)
           If Passo = 6 Then Digito2 = IIf(Soma > 1, 11 - Soma, 0)
       Next
       If (Digito1 = Val(Mid(pCNPJ, 13, 1)) And Digito2 = Val(Mid(pCNPJ, 14, 1))) Then Is_CNPJ = True
End Function
Rem ***

Rem *** VALIDA EMAIL
Public Function Is_Email(ByVal pEmail As String) As Boolean
       Dim conta As Integer, Flag As Integer, cValido As String
    
       Is_Email = False: pEmail = Trim(pEmail)
    
       If Len(pEmail) < 5 Then Exit Function
       If InStr(pEmail, "@") = 0 Then 'Verifica a existência de (@)
          Exit Function
       Else
          Flag = 0
          For conta = 1 To Len(pEmail)
              If Mid(pEmail, conta, 1) = "@" Then Flag = Flag + 1
          Next
          If Flag > 1 Then Exit Function
       End If
       If Left(pEmail, 1) = "@" Then
          Exit Function
       ElseIf Right(pEmail, 1) = "@" Then
              Exit Function
       ElseIf InStr(pEmail, ".@") > 0 Then
              Exit Function
       ElseIf InStr(pEmail, "@.") > 0 Then
              Exit Function
       End If
       If InStr(pEmail, ".") = 0 Then 'Verifica a existência de (.)
          Exit Function
       ElseIf Left(pEmail, 1) = "." Then
              Exit Function
       ElseIf Right(pEmail, 1) = "." Then
              Exit Function
       ElseIf InStr(pEmail, "..") > 0 Then
              Exit Function
       End If
       For conta = 1 To Len(pEmail) 'Verifica se existe caracter inválido
           cValido = Mid(pEmail, conta, 1)
           If Not (LCase(cValido) Like "[a-z]" Or cValido Like "[0-9]" Or cValido = "@" Or cValido = "." Or cValido = "-" Or cValido = "_") Then Exit Function
       Next
       Is_Email = True
End Function
Rem ***

Rem *** VERIFICA SE O VALOR É DO TIPO HORA ****
Public Function Is_Time(Hora As String)
       If Len(Hora) < 5 Then
          Is_Time = False
          Exit Function
       End If
       If Val(Left(Hora, 2)) > 60 Then
          Is_Time = False
          Exit Function
       End If
       If Val(Right(Hora, 2)) > 60 Then
          Is_Time = False
          Exit Function
       End If
       Is_Time = True
End Function
Rem *******************************************

Rem *** VERIFICANCO FERIADO NA DATA ***
Public Function Is_Holidays(aDayMonth As String) As Boolean
       Dim rstTbHoliday As New ADODB.Recordset
       Dim lOpenFeriado As Boolean
       
       S_Message "Verificando se existe arquivo..."
                       lOpenFeriado = F_ResearchTables("Tabela_Feriados")
                 
                       If Not lOpenFeriado Then
                          S_ErroBox "Tabela não existe...", _
                                        "A Tabela Feriado não existe no banco de dados atual...", _
                                        "Verificação de Tabelas..."
                          Exit Function
                       End If
                         
       S_Message "Estabelecendo Senteça de conexão..."
                       rstTbHoliday.Open "SELECT * From Tabela_Feriados Where (((Tabela_Feriados.FlagExclusao) = False)) ORDER BY Tabela_Feriados.DiaMes", _
                                                CnnConexao, adOpenKeyset, adCmdTable

       S_Message "Auto Busca Feriados..."
                       With rstTbHoliday
                              .Find "DiaMes='" & CStr(Day(aDayMonth)) & "/" & CStr(Month(aDayMonth)) & "'"
                              Is_Holidays = Not rstTbHoliday.EOF
                       End With
       
       S_EndOFMessage

       rstTbHoliday.Close
       Set rstTbHoliday = Nothing
End Function
Rem ***********************************

Rem *** VERIFICANCO FINAL DE SEMANA ***
Public Function Is_EndOFWeek(aDate As Date) As Boolean
       If Weekday(aDate) = 1 Or Weekday(aDate) = 7 Then
          Is_EndOFWeek = True
       Else
          Is_EndOFWeek = False
       End If
End Function
Rem ***********************************

Rem *** TABLE ALL STATES ***
Public Function is_States(aStates As String) As Boolean
         Dim Flag As Boolean
         
         Select Case aStates
                  Case "AC": Let Flag = True ' Acre
                  Case "AL": Let Flag = True ' Alagoas
                  Case "AM": Let Flag = True ' Amazonas
                  Case "AP": Let Flag = True ' Amapa
                  Case "BA": Let Flag = True ' Bahia
                  Case "CE": Let Flag = True ' Ceara
                  Case "DF": Let Flag = True ' Distrito Federal
                  Case "ES": Let Flag = True ' Espirito Santo
                  Case "GO": Let Flag = True ' Goias
                  Case "MA": Let Flag = True ' Maranhão
                  Case "MT": Let Flag = True ' Mato Grosso
                  Case "MS": Let Flag = True ' Mato Grosso do Sul
                  Case "MG": Let Flag = True ' Minas Gerais
                  Case "PA": Let Flag = True ' Para
                  Case "PB": Let Flag = True ' Paraiba
                  Case "PE": Let Flag = True ' Pernambuco
                  Case "PI": Let Flag = True ' Piaui
                  Case "PR": Let Flag = True ' Parana
                  Case "RJ": Let Flag = True ' Rio de Janeiro
                  Case "RN": Let Flag = True ' Rio Grande do Norte
                  Case "RO": Let Flag = True ' Rondonia
                  Case "RR": Let Flag = True ' Roraima
                  Case "RS": Let Flag = True ' Rio Grande do Sul
                  Case "SC": Let Flag = True ' Santa Catarina
                  Case "SE": Let Flag = True ' Sergipe
                  Case "SP": Let Flag = True ' São Paulo
                  Case "TO": Let Flag = True ' Tocantins
                  Case Else
                         Let Flag = False
                         S_ErroBox "Estado não Existe", _
                                       "Verifique a sua digitação pois o estado não Existe no padrâo...", _
                                       "Validação do Estado"
         End Select
          is_States = Flag
End Function
Rem *********************

Rem *** CHECK INSCRIÇÃO ESTADUAL ****************
Public Function is_StateRegistration(aUF As String, aNumber As String) As Boolean
         Dim strBase As String
         Dim strBase2 As String
         Dim strOrigem As String
         Dim strDigito1 As String
         Dim strDigito2 As String
         Dim intPos As Integer
         Dim intValor As Integer
         Dim intSoma As Integer
         Dim intResto As Integer
         Dim intNumero As Integer
         Dim intPeso As Integer
         Dim intDig As Integer
         Dim xNumber As String
    
         Let strBase = vbNullString
         Let strBase2 = vbNullString
         Let strOrigem = vbNullString
         If Trim(aNumber) = "ISENTO" Then GoTo GoF_StateRegistration
         Let xNumber = F_OnlyNumbers(aNumber)
         
         For intPos = 1 To Len(Trim(aNumber))
              If InStr(1, "0123456789P", Mid$(aNumber, intPos, 1), vbTextCompare) > 0 Then
                 Let strOrigem = strOrigem & Mid$(aNumber, intPos, 1)
              End If
         Next
         
         Select Case UCase(aUF)
                  Case "AC"    ' Acre
                         Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                         If Left(strBase, 2) = "01" And Mid$(strBase, 3, 2) <> "00" Then
                            Let intSoma = 0
                            For intPos = 1 To 8
                                 Let intValor = Val(Mid$(strBase, intPos, 1))
                                 Let intValor = intValor * (10 - intPos)
                                 Let intSoma = intSoma + intValor
                            Next
                            Let intResto = intSoma Mod 11
                            Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                            Let strBase2 = Left(strBase, 8) & strDigito1
                            If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                         End If
                  Case "AL"    ' Alagoas
                         Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                         If Left(strBase, 2) = "24" Then
                            Let intSoma = 0
                            For intPos = 1 To 8
                                 Let intValor = Val(Mid$(strBase, intPos, 1))
                                 Let intValor = intValor * (10 - intPos)
                                 Let intSoma = intSoma + intValor
                            Next
                            Let intSoma = intSoma * 10
                            Let intResto = intSoma Mod 11
                            Let strDigito1 = Right(IIf(intResto = 10, "0", Str(intResto)), 1)
                            Let strBase2 = Left(strBase, 8) & strDigito1
                            If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                         End If
                  Case "AM"    ' Amazonas
                         Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                         Let intSoma = 0
                         For intPos = 1 To 8
                              Let intValor = Val(Mid$(strBase, intPos, 1))
                              Let intValor = intValor * (10 - intPos)
                              Let intSoma = intSoma + intValor
                         Next
                         If intSoma < 11 Then
                            Let strDigito1 = Right(Str(11 - intSoma), 1)
                         Else
                            Let intResto = intSoma Mod 11
                            Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                        End If
                        Let strBase2 = Left(strBase, 8) & strDigito1
                        If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                 Case "AP"    ' Amapa
                        Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                        Let intPeso = 0
                        Let intDig = 0
                        If Left(strBase, 2) = "03" Then
                           Let intNumero = Val(Left(strBase, 8))
                           If intNumero >= 3000001 And intNumero <= 3017000 Then
                              Let intPeso = 5
                              Let intDig = 0
                           ElseIf intNumero >= 3017001 And intNumero <= 3019022 Then
                                   Let intPeso = 9
                                   Let intDig = 1
                           ElseIf intNumero >= 3019023 Then
                                   Let intPeso = 0
                                   Let intDig = 0
                           End If
                           Let intSoma = intPeso
                           For intPos = 1 To 8
                                Let intValor = Val(Mid$(strBase, intPos, 1))
                                Let intValor = intValor * (10 - intPos)
                                Let intSoma = intSoma + intValor
                           Next
                           Let intResto = intSoma Mod 11
                           Let intValor = 11 - intResto
                           If intValor = 10 Then
                              Let intValor = 0
                          ElseIf intValor = 11 Then
                                  Let intValor = intDig
                          End If
                          Let strDigito1 = Right(Str(intValor), 1)
                          Let strBase2 = Left(strBase, 8) & strDigito1
                          If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                        End If
                Case "BA"    ' Bahia
                       strBase = Left(Trim(strOrigem) & "00000000", 8)
                       If InStr(1, "0123458", Left(strBase, 1), vbTextCompare) > 0 Then
                          Let intSoma = 0
                          For intPos = 1 To 6
                               Let intValor = Val(Mid$(strBase, intPos, 1))
                               Let intValor = intValor * (8 - intPos)
                               Let intSoma = intSoma + intValor
                          Next
                          Let intResto = intSoma Mod 10
                          Let strDigito2 = Right(IIf(intResto = 0, "0", Str(10 - intResto)), 1)
                          Let strBase2 = Left(strBase, 6) & strDigito2
                          Let intSoma = 0
                          For intPos = 1 To 7
                               Let intValor = Val(Mid$(strBase2, intPos, 1))
                               Let intValor = intValor * (9 - intPos)
                               Let intSoma = intSoma + intValor
                          Next
                          Let intResto = intSoma Mod 10
                          Let strDigito1 = Right(IIf(intResto = 0, "0", Str(10 - intResto)), 1)
                        Else
                            Let intSoma = 0
                            For intPos = 1 To 6
                                 Let intValor = Val(Mid$(strBase, intPos, 1))
                                 Let intValor = intValor * (8 - intPos)
                                 Let intSoma = intSoma + intValor
                            Next
                            Let intResto = intSoma Mod 11
                            Let strDigito2 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                            Let strBase2 = Left(strBase, 6) & strDigito2
                            Let intSoma = 0
                            For intPos = 1 To 7
                                 Let intValor = Val(Mid$(strBase2, intPos, 1))
                                 Let intValor = intValor * (9 - intPos)
                                 Let intSoma = intSoma + intValor
                            Next
                            Let intResto = intSoma Mod 11
                            Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                        End If
                        Let strBase2 = Left(strBase, 6) & strDigito1 & strDigito2
                        If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                Case "CE"    ' Ceara
                        Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                        Let intSoma = 0
                        For intPos = 1 To 8
                             Let intValor = Val(Mid$(strBase, intPos, 1))
                             Let intValor = intValor * (10 - intPos)
                             Let intSoma = intSoma + intValor
                        Next
                        Let intResto = intSoma Mod 11
                        Let intValor = 11 - intResto
                        If intValor > 9 Then intValor = 0
                        Let strDigito1 = Right(Str(intValor), 1)
                        Let strBase2 = Left(strBase, 8) & strDigito1
                        If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                Case "DF"    ' Distrito Federal
                        Let strBase = Left(Trim(strOrigem) & "0000000000000", 13)
                        If Left(strBase, 3) = "073" Then
                            Let intSoma = 0
                            Let intPeso = 2
                            For intPos = 11 To 1 Step -1
                                 Let intValor = Val(Mid$(strBase, intPos, 1))
                                 Let intValor = intValor * intPeso
                                 Let intSoma = intSoma + intValor
                                 Let intPeso = intPeso + 1
                                 If intPeso > 9 Then Let intPeso = 2
                            Next
                            Let intResto = intSoma Mod 11
                            Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                            Let strBase2 = Left(strBase, 11) & strDigito1
                            Let intSoma = 0
                            Let intPeso = 2
                            For intPos = 12 To 1 Step -1
                                 Let intValor = Val(Mid$(strBase, intPos, 1))
                                 Let intValor = intValor * intPeso
                                 Let intSoma = intSoma + intValor
                                 Let intPeso = intPeso + 1
                                 If intPeso > 9 Then intPeso = 2
                            Next
                            Let intResto = intSoma Mod 11
                            Let strDigito2 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                            Let strBase2 = Left(strBase, 12) & strDigito2
                            If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                        End If
                 Case "ES"    ' Espirito Santo
                         Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                         Let intSoma = 0
                         For intPos = 1 To 8
                              Let intValor = Val(Mid$(strBase, intPos, 1))
                              Let intValor = intValor * (10 - intPos)
                              Let intSoma = intSoma + intValor
                         Next
                         Let intResto = intSoma Mod 11
                         Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                         Let strBase2 = Left(strBase, 8) & strDigito1
                         If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                 Case "GO"    ' Goias
                        Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                        If InStr(1, "10,11,15", Left(strBase, 2), vbTextCompare) > 0 Then
                           Let intSoma = 0
                           For intPos = 1 To 8
                                Let intValor = Val(Mid$(strBase, intPos, 1))
                                Let intValor = intValor * (10 - intPos)
                                Let intSoma = intSoma + intValor
                           Next
                           Let intResto = intSoma Mod 11
                           If intResto = 0 Then
                               Let strDigito1 = "0"
                           ElseIf intResto = 1 Then
                                   Let intNumero = Val(Left(strBase, 8))
                                   Let strDigito1 = Right(IIf(intNumero >= 10103105 And intNumero <= 10119997, "1", "0"), 1)
                            Else
                                Let strDigito1 = Right(Str(11 - intResto), 1)
                            End If
                            Let strBase2 = Left(strBase, 8) & strDigito1
                            If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                        End If
                Case "MA"    ' Maranhão
                        Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                        If Left(strBase, 2) = "12" Then
                            Let intSoma = 0
                            For intPos = 1 To 8
                                 Let intValor = Val(Mid$(strBase, intPos, 1))
                                 Let intValor = intValor * (10 - intPos)
                                 Let intSoma = intSoma + intValor
                            Next
                            Let intResto = intSoma Mod 11
                            Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                            Let strBase2 = Left(strBase, 8) & strDigito1
                            If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                        End If
                 Case "MT"    ' Mato Grosso
                         Let strBase = Left(Trim(strOrigem) & "0000000000", 10)
                         Let intSoma = 0
                         Let intPeso = 2
                         For intPos = 10 To 1 Step -1
                              Let intValor = Val(Mid$(strBase, intPos, 1))
                              Let intValor = intValor * intPeso
                              Let intSoma = intSoma + intValor
                              Let intPeso = intPeso + 1
                              If intPeso > 9 Then Let intPeso = 2
                         Next
                         Let intResto = intSoma Mod 11
                         Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                         Let strBase2 = Left(strBase, 10) & strDigito1
                         If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                 Case "MS"    ' Mato Grosso do Sul
                         Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                         If Left(strBase, 2) = "28" Then
                            Let intSoma = 0
                            For intPos = 1 To 8
                                 Let intValor = Val(Mid$(strBase, intPos, 1))
                                 Let intValor = intValor * (10 - intPos)
                                 Let intSoma = intSoma + intValor
                            Next
                            Let intResto = intSoma Mod 11
                            Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                            Let strBase2 = Left(strBase, 8) & strDigito1
                            If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                        End If
                 Case "MG"    ' Minas Gerais
                        Let strBase = Left(Trim(strOrigem) & "0000000000000", 13)
                        Let strBase2 = Left(strBase, 3) & "0" & Mid$(strBase, 4, 8)
                        Let intNumero = 2
                        For intPos = 1 To 12
                             Let intValor = Val(Mid$(strBase2, intPos, 1))
                             Let intNumero = IIf(intNumero = 2, 1, 2)
                             Let intValor = intValor * intNumero
                             If intValor > 9 Then
                                Let strDigito1 = Format(intValor, "00")
                                Let intValor = Val(Left(strDigito1, 1)) + Val(Right(strDigito1, 1))
                             End If
                             Let intSoma = intSoma + intValor
                        Next
                        Let intValor = intSoma
                        While Right(Format(intValor, "000"), 1) <> "0"
                                intValor = intValor + 1
                        Wend
                        Let strDigito1 = Right(Format(intValor - intSoma, "00"), 1)
                        Let strBase2 = Left(strBase, 11) & strDigito1
                        Let intSoma = 0
                        Let intPeso = 2
                        For intPos = 12 To 1 Step -1
                             Let intValor = Val(Mid$(strBase2, intPos, 1))
                             Let intValor = intValor * intPeso
                             Let intSoma = intSoma + intValor
                             Let intPeso = intPeso + 1
                             If intPeso > 11 Then Let intPeso = 2
                        Next
                        Let intResto = intSoma Mod 11
                        Let strDigito2 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                        Let strBase2 = strBase2 & strDigito2
                        If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                 Case "PA"    ' Para
                        Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                        If Left(strBase, 2) = "15" Then
                            Let intSoma = 0
                            For intPos = 1 To 8
                                 Let intValor = Val(Mid$(strBase, intPos, 1))
                                 Let intValor = intValor * (10 - intPos)
                                 Let intSoma = intSoma + intValor
                            Next
                            Let intResto = intSoma Mod 11
                            Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                            Let strBase2 = Left(strBase, 8) & strDigito1
                            If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                        End If
                 Case "PB"    ' Paraiba
                         Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                         Let intSoma = 0
                         For intPos = 1 To 8
                              Let intValor = Val(Mid$(strBase, intPos, 1))
                              Let intValor = intValor * (10 - intPos)
                              Let intSoma = intSoma + intValor
                         Next
                         Let intResto = intSoma Mod 11
                         Let intValor = 11 - intResto
                         If intValor > 9 Then Let intValor = 0
                         Let strDigito1 = Right(Str(intValor), 1)
                         Let strBase2 = Left(strBase, 8) & strDigito1
                         If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                 Case "PE"    ' Pernambuco
                        Let strBase = Left(Trim(strOrigem) & "00000000000000", 14)
                        Let intSoma = 0
                        Let intPeso = 2
                        For intPos = 13 To 1 Step -1
                             Let intValor = Val(Mid$(strBase, intPos, 1))
                             Let intValor = intValor * intPeso
                             Let intSoma = intSoma + intValor
                             Let intPeso = intPeso + 1
                             If intPeso > 9 Then Let intPeso = 2
                        Next
                        Let intResto = intSoma Mod 11
                        Let intValor = 11 - intResto
                        If intValor > 9 Then intValor = intValor - 10
                        Let strDigito1 = Right(Str(intValor), 1)
                        Let strBase2 = Left(strBase, 13) & strDigito1
                        If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                 Case "PI"    ' Piaui
                        Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                        Let intSoma = 0
                        For intPos = 1 To 8
                             Let intValor = Val(Mid$(strBase, intPos, 1))
                             Let intValor = intValor * (10 - intPos)
                             Let intSoma = intSoma + intValor
                        Next
                        Let intResto = intSoma Mod 11
                        Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                        Let strBase2 = Left(strBase, 8) & strDigito1
                        If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                 Case "PR"    ' Parana
                        Let strBase = Left(Trim(strOrigem) & "0000000000", 10)
                        Let intSoma = 0
                        Let intPeso = 2
                        For intPos = 8 To 1 Step -1
                             Let intValor = Val(Mid$(strBase, intPos, 1))
                             Let intValor = intValor * intPeso
                             Let intSoma = intSoma + intValor
                             Let intPeso = intPeso + 1
                             If intPeso > 7 Then Let intPeso = 2
                        Next
                        Let intResto = intSoma Mod 11
                        Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                        Let strBase2 = Left(strBase, 8) & strDigito1
                        Let intSoma = 0
                        Let intPeso = 2
                        For intPos = 9 To 1 Step -1
                             Let intValor = Val(Mid$(strBase2, intPos, 1))
                             Let intValor = intValor * intPeso
                             Let intSoma = intSoma + intValor
                             Let intPeso = intPeso + 1
                             If intPeso > 7 Then Let intPeso = 2
                        Next
                        Let intResto = intSoma Mod 11
                        Let strDigito2 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                        Let strBase2 = strBase2 & strDigito2
                        If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                 Case "RJ"    ' Rio de Janeiro
                        Let strBase = Left(Trim(strOrigem) & "00000000", 8)
                        Let intSoma = 0
                        Let intPeso = 2
                        For intPos = 7 To 1 Step -1
                             Let intValor = Val(Mid$(strBase, intPos, 1))
                             Let intValor = intValor * intPeso
                             Let intSoma = intSoma + intValor
                             Let intPeso = intPeso + 1
                             If intPeso > 7 Then Let intPeso = 2
                        Next
                        Let intResto = intSoma Mod 11
                        Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                        Let strBase2 = Left(strBase, 7) & strDigito1
                        If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                 Case "RN"    ' Rio Grande do Norte
                        Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                        If Left(strBase, 2) = "20" Then
                            Let intSoma = 0
                            For intPos = 1 To 8
                                 Let intValor = Val(Mid$(strBase, intPos, 1))
                                 Let intValor = intValor * (10 - intPos)
                                 Let intSoma = intSoma + intValor
                            Next
                            Let intSoma = intSoma * 10
                            Let intResto = intSoma Mod 11
                            Let strDigito1 = Right(IIf(intResto > 9, "0", Str(intResto)), 1)
                            Let strBase2 = Left(strBase, 8) & strDigito1
                            If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                        End If
                 Case "RO"    ' Rondonia
                        Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                        Let strBase2 = Mid$(strBase, 4, 5)
                        Let intSoma = 0
                        For intPos = 1 To 5
                             Let intValor = Val(Mid$(strBase2, intPos, 1))
                             Let intValor = intValor * (7 - intPos)
                             Let intSoma = intSoma + intValor
                        Next
                        Let intResto = intSoma Mod 11
                        Let intValor = 11 - intResto
                        If intValor > 9 Then Let intValor = intValor - 10

                        Let strDigito1 = Right(Str(intValor), 1)
                        Let strBase2 = Left(strBase, 8) & strDigito1
                        If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                 Case "RR"    ' Roraima
                        Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                        If Left(strBase, 2) = "24" Then
                            Let intSoma = 0
                            For intPos = 1 To 8
                                 Let intValor = Val(Mid$(strBase, intPos, 1))
                                 Let intValor = intValor * (10 - intPos)
                                 Let intSoma = intSoma + intValor
                            Next
                            Let intResto = intSoma Mod 9
                            Let strDigito1 = Right(Str(intResto), 1)
                            Let strBase2 = Left(strBase, 8) & strDigito1
                            If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                        End If
                 Case "RS"    ' Rio Grande do Sul
                        Let strBase = Left(Trim(strOrigem) & "0000000000", 10)
                        Let intNumero = Val(Left(strBase, 3))
                        If intNumero > 0 And intNumero < 468 Then
                           Let intSoma = 0
                            intPeso = 2
                            For intPos = 9 To 1 Step -1
                                 Let intValor = Val(Mid$(strBase, intPos, 1))
                                 Let intValor = intValor * intPeso
                                 Let intSoma = intSoma + intValor
                                 Let intPeso = intPeso + 1
                                 If intPeso > 9 Then Let intPeso = 2
                            Next
                            Let intResto = intSoma Mod 11
                            Let intValor = 11 - intResto
                            If intValor > 9 Then Let intValor = 0

                            Let strDigito1 = Right(Str(intValor), 1)
                            Let strBase2 = Left(strBase, 9) & strDigito1
                            If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                        End If
                 Case "SC"    ' Santa Catarina
                        Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                        Let intSoma = 0
                        For intPos = 1 To 8
                             Let intValor = Val(Mid$(strBase, intPos, 1))
                             Let intValor = intValor * (10 - intPos)
                             Let intSoma = intSoma + intValor
                        Next
                        Let intResto = intSoma Mod 11
                        Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                        Let strBase2 = Left(strBase, 8) & strDigito1
                        If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                Case "SE"    ' Sergipe
                        Let strBase = Left(Trim(strOrigem) & "000000000", 9)
                        Let intSoma = 0
                        For intPos = 1 To 8
                             Let intValor = Val(Mid$(strBase, intPos, 1))
                             Let intValor = intValor * (10 - intPos)
                             Let intSoma = intSoma + intValor
                        Next
                        Let intResto = intSoma Mod 11
                        Let intValor = 11 - intResto
                        If intValor > 9 Then Let intValor = 0

                        Let strDigito1 = Right(Str(intValor), 1)
                        Let strBase2 = Left(strBase, 8) & strDigito1
                        If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                 Case "SP"    ' São Paulo
                        If Left(strOrigem, 1) = "P" Then
                           Let strBase = Left(Trim(strOrigem) & "0000000000000", 13)
                           Let strBase2 = Mid$(strBase, 2, 8)
                           Let intSoma = 0
                           Let intPeso = 1
                           For intPos = 1 To 8
                                Let intValor = Val(Mid$(strBase, intPos, 1))
                                Let intValor = intValor * intPeso
                                Let intSoma = intSoma + intValor
                                Let intPeso = intPeso + 1
                                If intPeso = 2 Then Let intPeso = 3
                                If intPeso = 9 Then Let intPeso = 10
                            Next
                            Let intResto = intSoma Mod 11
                            Let strDigito1 = Right(Str(intResto), 1)
                            Let strBase2 = Left(strBase, 8) & strDigito1 & Mid$(strBase, 11, 3)
                        Else
                            Let strBase = Left(Trim(strOrigem) & "000000000000", 12)
                            Let intSoma = 0
                            Let intPeso = 1
                            For intPos = 1 To 8
                                 Let intValor = Val(Mid$(strBase, intPos, 1))
                                 Let intValor = intValor * intPeso
                                 Let intSoma = intSoma + intValor
                                 Let intPeso = intPeso + 1
                                 If intPeso = 2 Then Let intPeso = 3
                                 If intPeso = 9 Then Let intPeso = 10
                            Next
                            Let intResto = intSoma Mod 11
                            Let strDigito1 = Right(Str(intResto), 1)
                            Let strBase2 = Left(strBase, 8) & strDigito1 & Mid$(strBase, 10, 2)
                            Let intSoma = 0
                            Let intPeso = 2
                            For intPos = 11 To 1 Step -1
                                 Let intValor = Val(Mid$(strBase, intPos, 1))
                                 Let intValor = intValor * intPeso
                                 Let intSoma = intSoma + intValor
                                 Let intPeso = intPeso + 1
                                 If intPeso > 10 Then Let intPeso = 2
                            Next
                            Let intResto = intSoma Mod 11
                            Let strDigito2 = Right(Str(intResto), 1)
                            Let strBase2 = strBase2 & strDigito2
                        End If
                        If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                 Case "TO"    ' Tocantins
                        Let strBase = Left(Trim(strOrigem) & "00000000000", 11)
                        If InStr(1, "01,02,03,99", Mid$(strBase, 3, 2), vbTextCompare) > 0 Then
                           Let strBase2 = Left(strBase, 2) & Mid$(strBase, 5, 6)
                           Let intSoma = 0
                           For intPos = 1 To 8
                                Let intValor = Val(Mid$(strBase2, intPos, 1))
                                Let intValor = intValor * (10 - intPos)
                                Let intSoma = intSoma + intValor
                           Next
                           Let intResto = intSoma Mod 11
                           Let strDigito1 = Right(IIf(intResto < 2, "0", Str(11 - intResto)), 1)
                           Let strBase2 = Left(strBase, 10) & strDigito1
                           If strBase2 = strOrigem Then GoTo GoF_StateRegistration
                        End If
         End Select
         
         is_StateRegistration = False
         Exit Function
        
GoF_StateRegistration:
              is_StateRegistration = True
End Function
Rem *******************************************

Rem *** RETORNA SE EXISTE NA TABELA ***
Public Function is_FindRegister(argTable As String, argFields As String, ArgID As Integer) As Boolean
       On Error GoTo Gois_FindRegister
       
       Dim rstTable As New ADODB.Recordset
       Dim SqlTable As String
       
       If Trim(argTable) = vbNullString Or Trim(argFields) = vbNullString Or ArgID = 0 Then
          is_FindRegister = vbNullString
       End If
       
       Let SqlTable = "Select " & argTable & "." & argFields & _
                      " From " & argTable & _
                      " Where (((" & argTable & ".FlagExclusao)=False) and ((" & argTable & "." & argFields & ")=" & ArgID & "))"
                      
       rstTable.Open SqlTable, , adOpenForwardOnly, adLockReadOnly
       With rstTable
            If .RecordCount > 0 Then
               is_FindRegister = True
            Else
               is_FindRegister = False
            End If
       End With
       Exit Function
       
Gois_FindRegister:
        If IniRegisterSuportEmailErr Then
            S_ErroBoxEmail "Houve uma falha ao montar a sequência SQL", _
                           "O sistema esta notificando o suporte via e-mail", _
                           "Validação de Retorno", "is_FindRegister", Err.Number
        Else
            S_ErroBox "Houve uma falha ao montar a sequência SQL", _
                      "Contate o seu suporte para a solução deste problema", _
                      "Validação de Retorno"
        End If
        is_FindRegister = False
End Function
Rem ***********************************
