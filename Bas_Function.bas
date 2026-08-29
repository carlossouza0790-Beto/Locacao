Attribute VB_Name = "BasFunction"
Option Explicit

Dim fso As New FileSystemObject
Private myXML As DOMDocument60
Private X As IXMLDOMNode

Private Const KEYEVENTF_KEYUP = &H2
Private Const INPUT_KEYBOARD = 1
Private Type KEYBDINPUT
   wVk As Integer
   wScan As Integer
   dwflags As Long
   time As Long
   dwExtraInfo As Long
End Type

Private Type GENERALINPUT
   dwType As Long
   xi(0 To 23) As Byte
End Type

Public Declare Function SendInput Lib "user32.dll" (ByVal nInputs As Long, pInputs As GENERALINPUT, ByVal cbSize As Long) As Long
Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (pDst As Any, pSrc As Any, ByVal ByteLen As Long)

Dim Unidade(1 To 9)
Dim Dezena(0 To 17)
Dim Centena(1 To 9)
Dim Inteiro As String
Dim Tamanho
Global resposta As Integer 'retorno do frmDBox

Private Type STARTUPINFO
      cb As Long
      lpReserved As String
      lpDesktop As String
      lpTitle As String
      dwX As Long
      dwY As Long
      dwXSize As Long
      dwYSize As Long
      dwXCountChars As Long
      dwYCountChars As Long
      dwFillAttribute As Long
      dwflags As Long
      wShowWindow As Integer
      cbReserved2 As Integer
      lpReserved2 As Long
      hStdInput As Long
      hStdOutput As Long
      hStdError As Long
   End Type

   Private Type PROCESS_INFORMATION
      hProcess As Long
      hThread As Long
      dwProcessID As Long
      dwThreadID As Long
   End Type
  
Public Const SW_HIDE = 0
Public Const STARTF_USESHOWWINDOW = &H1

   Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal _
      hHandle As Long, ByVal dwMilliseconds As Long) As Long

   Private Declare Function CreateProcessA Lib "kernel32" (ByVal _
      lpApplicationName As String, ByVal lpCommandLine As String, ByVal _
      lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, _
      ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, _
      ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As String, _
      lpStartupInfo As STARTUPINFO, lpProcessInformation As _
      PROCESS_INFORMATION) As Long

   Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
   Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As Long, lpExitCode As Long) As Long

   Private Const NORMAL_PRIORITY_CLASS = &H20&
   Private Const INFINITE = -1&
   Dim JaneiroAtual As Double
   Dim FevereiroAtual As Double
   Dim MarcoAtual As Double
   Dim AbrilAtual As Double
   Dim MaioAtual As Double
   Dim JunhoAtual As Double
   Dim JulhoAtual As Double
   Dim AgostoAtual As Double
   Dim Setembroatual As Double
   Dim OutubroAtual As Double
   Dim NovembroAtual As Double
   Dim DezembroAtual As Double
        
   Dim DespesasJaneiro As Double
   Dim DespesasFevereiro As Double
   Dim DespesasMarco As Double
   Dim DespesasAbril As Double
   Dim DespesasMaio As Double
   Dim DespesasJunho As Double
   Dim DespesasJulho As Double
   Dim DespesasAgosto As Double
   Dim DespesasSetembro As Double
   Dim DespesasOutubro As Double
   Dim DespesasNovembro As Double
   Dim DespesasDezembro As Double
   Dim JaneiroAnterior As Double
   Dim FevereiroAnterior As Double
   Dim MarcoAnterior As Double
   Dim AbrilAnterior As Double
   Dim MaioAnterior As Double
   Dim JunhoAnterior As Double
   Dim JulhoAnterior As Double
   Dim AgostoAnterior As Double
   Dim SetembroAnterior As Double
   Dim OutubroAnterior As Double
   Dim NovembroAnterior As Double
   Dim DezembroAnterior As Double

Rem *** READ IN THE FILE INI ***
Public Function F_ReadINI(FileName As String, Section As String, Key As String)
       Ret = Space$(255)
       RetLen = GetPrivateProfileString(Section, Key, vbNullString, Ret, Len(Ret), FileName)
       Ret = Left$(Ret, RetLen)
       F_ReadINI = Ret
End Function
Rem ***********************

Rem *** RESEARCH TABELS IN A DATA BASE *****************
Public Function F_ResearchTables(argName As String) As Boolean
       On Error GoTo errResearchTables
       
       Dim rstSchema As ADODB.Recordset
       Dim FlagFind As Boolean
       
       Let pResearchTables = argName
       
       'Tabelas
       Set rstSchema = CnnConexao.OpenSchema(adSchemaTables, Array(Empty, Empty, argName, "TABLE"))
       If rstSchema.EOF Then
          Let FlagFind = False
       Else
          Let FlagFind = True
       End If
       rstSchema.Close
       If FlagFind Then GoTo errResearchTables
       
       'Store Procedures
       Set rstSchema = CnnConexao.OpenSchema(adSchemaTables, Array(Empty, Empty, argName, "VIEW"))
       If rstSchema.EOF Then
          Let FlagFind = False
       Else
          Let FlagFind = True
       End If
       rstSchema.Close
       
       If Not FlagFind Then
          S_ErroBox "Tabela não Encontrada...", _
                        "Não foi encontrado a tabela " & UCase(argName), _
                        "Verificação no Banco de Dados"
       End If

errResearchTables:
                   F_ResearchTables = FlagFind
                   Exit Function
End Function
Rem ***************************************************

Rem *** KEY REGISTER THE SYSTEM ******************************************************
Public Function F_KeyViewRegister(aCodeSoftware As String) As String
       Dim CountAll As Integer
       Dim LetterValue As String
       Dim ResultValue As Integer
       Dim ValueLetter As Integer

       Let LetterValue = vbNullString
       For CountAll = 1 To Len(aCodeSoftware)
            If Not IsNumeric(Mid(aCodeSoftware, CountAll, 1)) Then
               Let ValueLetter = Asc(Mid(aCodeSoftware, CountAll, 1))
            Else
               Let ValueLetter = Mid(aCodeSoftware, CountAll, 1)
            End If
            
            Let ResultValue = ValueLetter + CountAll
            If ResultValue > 9 Then
               LetterValue = LetterValue & Right(Str(ResultValue), 1)
            Else
               LetterValue = LetterValue & Trim(Str(ResultValue))
            End If
        Next
        
        F_KeyViewRegister = LetterValue
End Function
Rem ********************************************************************

Rem *** CHANGER OF ACCENT IN THE WORD ***
Public Function F_ChangerAccent(ByVal sTexto As String) As String
       Dim sAcentos(2, 28) As String
       Dim sCaracter As String
       Dim bAcentos As Boolean
       Dim i As Integer, j As Integer

       sAcentos(1, 1) = "Á": sAcentos(2, 1) = "A"
       sAcentos(1, 2) = "É": sAcentos(2, 2) = "E"
       sAcentos(1, 3) = "Í": sAcentos(2, 3) = "I"
       sAcentos(1, 4) = "Ó": sAcentos(2, 4) = "O"
       sAcentos(1, 5) = "Ú": sAcentos(2, 5) = "U"
       sAcentos(1, 6) = "Ê": sAcentos(2, 6) = "E"
       sAcentos(1, 7) = "Ô": sAcentos(2, 7) = "O"
       sAcentos(1, 8) = "Ã": sAcentos(2, 8) = "A"
       sAcentos(1, 9) = "´": sAcentos(2, 9) = " "
       sAcentos(1, 10) = "`": sAcentos(2, 10) = " "
       sAcentos(1, 11) = "~": sAcentos(2, 11) = " "
       sAcentos(1, 12) = "'": sAcentos(2, 12) = " "
       sAcentos(1, 13) = "Ç": sAcentos(2, 13) = "C"
       sAcentos(1, 14) = "Õ": sAcentos(2, 14) = "O"
       
       sAcentos(1, 15) = "á": sAcentos(2, 15) = "a"
       sAcentos(1, 16) = "é": sAcentos(2, 16) = "e"
       sAcentos(1, 17) = "í": sAcentos(2, 17) = "i"
       sAcentos(1, 18) = "ó": sAcentos(2, 18) = "o"
       sAcentos(1, 19) = "ú": sAcentos(2, 19) = "u"
       sAcentos(1, 20) = "ê": sAcentos(2, 20) = "e"
       sAcentos(1, 21) = "ô": sAcentos(2, 21) = "o"
       sAcentos(1, 22) = "ã": sAcentos(2, 22) = "a"
       sAcentos(1, 23) = "´": sAcentos(2, 23) = " "
       sAcentos(1, 24) = "`": sAcentos(2, 24) = " "
       sAcentos(1, 25) = "~": sAcentos(2, 25) = " "
       sAcentos(1, 26) = "'": sAcentos(2, 26) = " "
       sAcentos(1, 27) = "ç": sAcentos(2, 27) = "c"
       sAcentos(1, 28) = "õ": sAcentos(2, 28) = "o"
       F_ChangerAccent = sTexto 'Coloca o texto original como retorno
       For i = 1 To Len(sTexto)
           sCaracter = Mid$(sTexto, i, 1) 'Testa cada caracter
           If Asc(sCaracter) >= 192 And Asc(sCaracter) <= 255 Or (Asc(sCaracter) = 39 Or Asc(sCaracter) = 96 Or Asc(sCaracter) = 126 Or Asc(sCaracter) = 180) Then
              bAcentos = True 'Indica a presença de acentos
              Exit For
           End If
       Next
        
       If bAcentos = True Then
          For i = 1 To Len(sTexto) 'Comparamos cada caracter com os elementos da matriz
              For j = 1 To 28
                  sCaracter = Mid$(sTexto, i, 1)
                  If Asc(sCaracter) >= 192 And Asc(sCaracter) <= 255 Or (Asc(sCaracter) = 39 Or Asc(sCaracter) = 96 Or Asc(sCaracter) = 126 Or Asc(sCaracter) = 180) Then
                     If sCaracter = sAcentos(1, j) Then
                        Mid$(sTexto, i, 1) = sAcentos(2, j)
                        F_ChangerAccent = sTexto
                     End If
                  End If
              Next
          Next
       End If
End Function
Rem *************************************
'Tira acentos que dão erro no Banco de dados
Public Function F_ChangerAccentBD(ByVal sTexto As String) As String
       Dim sAcentos(2, 5) As String
       Dim sCaracter As String
       Dim bAcentos As Boolean
       Dim i As Integer, j As Integer
       sAcentos(1, 1) = "´": sAcentos(2, 1) = " "
       sAcentos(1, 2) = "`": sAcentos(2, 2) = " "
       sAcentos(1, 3) = "'": sAcentos(2, 3) = " "
       sAcentos(1, 4) = "´": sAcentos(2, 4) = " "
       sAcentos(1, 5) = "`": sAcentos(2, 5) = " "
       F_ChangerAccentBD = sTexto 'Coloca o texto original como retorno
       For i = 1 To Len(sTexto)
           sCaracter = Mid$(sTexto, i, 1) 'Testa cada caracter
           If Asc(sCaracter) >= 192 And Asc(sCaracter) <= 255 Or (Asc(sCaracter) = 39 Or Asc(sCaracter) = 96 Or Asc(sCaracter) = 126 Or Asc(sCaracter) = 180) Then
              bAcentos = True 'Indica a presença de acentos
              Exit For
           End If
       Next
        
       If bAcentos = True Then
          For i = 1 To Len(sTexto) 'Comparamos cada caracter com os elementos da matriz
              For j = 1 To 5
                  sCaracter = Mid$(sTexto, i, 1)
                  If Asc(sCaracter) >= 192 And Asc(sCaracter) <= 255 Or (Asc(sCaracter) = 39 Or Asc(sCaracter) = 96 Or Asc(sCaracter) = 126 Or Asc(sCaracter) = 180) Then
                     If sCaracter = sAcentos(1, j) Then
                        Mid$(sTexto, i, 1) = sAcentos(2, j)
                        F_ChangerAccentBD = sTexto
                     End If
                  End If
              Next
          Next
       End If
End Function

Rem *** CHANGER OF ACCENT IN THE WORD ***
Public Function F_ChangerAccentHTML(ByVal sTexto As String) As String
       Dim sAcentos(2, 27) As String
       Dim sTextoNew As String
       Dim sCaracter As String
       Dim bAcentos As Boolean
       Dim i As Integer, j As Integer

On Error GoTo errF_ChangerAccentHTML

       sAcentos(1, 1) = "á": sAcentos(2, 1) = "&aacute;"
       sAcentos(1, 2) = "é": sAcentos(2, 2) = "&eacute;"
       sAcentos(1, 3) = "í": sAcentos(2, 3) = "&iacute;"
       sAcentos(1, 4) = "ó": sAcentos(2, 4) = "&oacute;"
       sAcentos(1, 5) = "ú": sAcentos(2, 5) = "&uacute;"
       sAcentos(1, 6) = "ê": sAcentos(2, 6) = "&ecirc;"
       sAcentos(1, 7) = "ô": sAcentos(2, 7) = "&ocirc;"
       sAcentos(1, 8) = "ã": sAcentos(2, 8) = "&atilde;"
       sAcentos(1, 9) = "´": sAcentos(2, 9) = " "
       sAcentos(1, 10) = "`": sAcentos(2, 10) = " "
       sAcentos(1, 11) = "~": sAcentos(2, 11) = " "
       sAcentos(1, 12) = "'": sAcentos(2, 12) = " "
       sAcentos(1, 13) = "ç": sAcentos(2, 13) = "&ccedil;"
       sAcentos(1, 14) = "õ": sAcentos(2, 14) = "&otilde;"
       
       sAcentos(1, 15) = "Á": sAcentos(2, 15) = "&Aacute;"
       sAcentos(1, 16) = "É": sAcentos(2, 16) = "&Eacute;"
       sAcentos(1, 17) = "Í": sAcentos(2, 17) = "&Iacute;"
       sAcentos(1, 18) = "Ó": sAcentos(2, 18) = "&Oacute;"
       sAcentos(1, 19) = "Ú": sAcentos(2, 19) = "&Uacute;"
       sAcentos(1, 20) = "Ê": sAcentos(2, 20) = "&Ecirc;"
       sAcentos(1, 21) = "Ô": sAcentos(2, 21) = "&Ocirc;"
       sAcentos(1, 22) = "Â": sAcentos(2, 22) = "&Acirc;"
       sAcentos(1, 23) = "Ã": sAcentos(2, 23) = "&Atilde;"
       sAcentos(1, 24) = "Ç": sAcentos(2, 24) = "&Ccedil;"
       sAcentos(1, 25) = "Õ": sAcentos(2, 25) = "&Otilde;"
       sAcentos(1, 26) = "°": sAcentos(2, 26) = "&#176;"
       sAcentos(1, 27) = "ª": sAcentos(2, 27) = "&#170;"
        
       sTextoNew = sTexto
          
       Dim ArrayTexto() As String
       ReDim ArrayTexto(Len(sTextoNew))
       For i = 1 To Len(sTextoNew)
           ArrayTexto(i) = Mid$(sTextoNew, i, 1)
       Next
          
       For i = 1 To UBound(ArrayTexto)
           sCaracter = ArrayTexto(i)
           If Asc(sCaracter) >= 192 And Asc(sCaracter) <= 255 Or (Asc(sCaracter) = 39 Or Asc(sCaracter) = 96 Or Asc(sCaracter) = 126 Or Asc(sCaracter) = 180) Then
              For j = 1 To 27 'Loop que compara cada no do array  ao caracter posicionado pelo for I
                  If Asc(sCaracter) >= 192 And Asc(sCaracter) <= 255 Or (Asc(sCaracter) = 39 Or Asc(sCaracter) = 96 Or Asc(sCaracter) = 126 Or Asc(sCaracter) = 180) Then
                     If sCaracter = sAcentos(1, j) Then
                        ArrayTexto(i) = sAcentos(2, j) 'Replace(sTexto, Mid(sTexto, i, 1), sAcentos(2, j))
                     End If
                  End If
               Next
           End If
       Next
          
       Dim TextoOriginal As String
       Let TextoOriginal = vbNullString
       For i = 0 To UBound(ArrayTexto)
           TextoOriginal = TextoOriginal + ArrayTexto(i)
       Next
       F_ChangerAccentHTML = TextoOriginal
       
       Exit Function
       
errF_ChangerAccentHTML:
        F_ChangerAccentHTML = vbNullString
End Function
Rem *************************************
Rem *** retira as marcações do cnpj, cpj e cei
Public Function F_OnlyNumbers(aSeguencia As String) As String
       If aSeguencia <> "" Then
            Dim Letra As String
            Dim pContadorLoop As Integer
            For pContadorLoop = 1 To Len(aSeguencia)
                If IsNumeric(Mid(aSeguencia, pContadorLoop, 1)) Then
                   Letra = Letra + Mid(aSeguencia, pContadorLoop, 1)
                End If
            Next
            F_OnlyNumbers = Letra
        End If
End Function
Rem ***

Rem *** IT LOOKS CODE POST *******************************************************************
Public Function F_FindCodePost(aForm As Form, aCode As String) As Boolean
       Dim rstCep As New ADODB.Recordset
       Dim cmdCep As New ADODB.Command
          
       If Not F_ResearchTables("SystemTabela_Cep") Then GoTo GoF_FindCodePost
       If Trim(aCode) = vbNullString Then GoTo GoF_FindCodePost
       
       S_Message "Consultando Ceps..."
                Set cmdCep.ActiveConnection = CnnConexao
                    cmdCep.CommandText = "SPSystem_ReturnCep"
                Set rstCep = cmdCep.Execute(, Array(aCode & "%"), adCmdStoredProc)
                With rstCep
                     If .RecordCount > 0 Then
                        If .RecordCount > 1 Then
                           Select Case LCase(aForm.ActiveControl.Name)
                                  Case "mascep"
                                       aForm.LabelCep.Caption = "<< Clique aqui para ver mais Ceps"
                                       aForm.LabelCep.Visible = True
                                  Case "mascepcobranca"
                                       aForm.LabelCepCobranca.Caption = "<< Clique aqui para ver mais Ceps"
                                       aForm.LabelCepCobranca.Visible = True
                           End Select
                        Else
                           Select Case LCase(aForm.ActiveControl.Name)
                                  Case "mascep"
                                       aForm.txtEndereco.Text = Trim(IIf(IsNull(!Logradouro), vbNullString, !Logradouro) & " " & IIf(IsNull(!Endereco), vbNullString, !Endereco))
                                       aForm.txtComplemento.Text = IIf(IsNull(!Complemento), vbNullString, !Complemento)
                                       aForm.txtBairro.Text = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                                       aForm.txtCidade.Text = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                                       aForm.txtEstado.Text = IIf(IsNull(!Sigla), vbNullString, !Sigla)
                                  Case "mascepcobranca"
                                       aForm.txtEnderecoCobranca.Text = Trim(IIf(IsNull(!Logradouro), vbNullString, !Logradouro) & " " & IIf(IsNull(!Endereco), vbNullString, !Endereco))
                                       aForm.txtComplementoCobranca.Text = IIf(IsNull(!Complemento), vbNullString, !Complemento)
                                       aForm.txtBairroCobranca.Text = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                                       aForm.txtCidadeCobranca.Text = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                                       aForm.txtEstadoCobranca.Text = IIf(IsNull(!Sigla), vbNullString, !Sigla)
                           End Select
                           F_FindCodePost = True
                        End If
                     End If
                End With
       S_EndOFMessage
       rstCep.Close
       Set rstCep = Nothing
       Set cmdCep = Nothing
       Exit Function
       
GoF_FindCodePost:
            S_EndOFMessage
            rstCep.Close
            Set rstCep = Nothing
            Set cmdCep = Nothing
            F_FindCodePost = False
End Function
Rem **************************************************************************


Rem *** ENCRYPT TEXT ***************************************************
Public Function F_EncryptText(strText As String, ByVal strPwd As String)
       Dim i As Integer, c As Integer
       Dim StrBuff As String
    
       If Not CASE_SENSITIVE_PASSWORD Then
          strPwd = UCase$(strPwd)
       End If
    
       'Encrypt string
       If Len(strPwd) Then
          For i = 1 To Len(strText)
              c = Asc(Mid$(strText, i, 1))
              c = c + Asc(Mid$(strPwd, (i Mod Len(strPwd)) + 1, 1))
              StrBuff = StrBuff & Chr$(c And &HFF)
          Next i
       Else
           StrBuff = strText
       End If
       F_EncryptText = StrBuff
End Function
Rem ********************************************************************

Rem *** DECRYPT TEXT ENCRYPTED WITH ENCRYP TEXT ************************
Public Function F_DecryptText(strText As String, ByVal strPwd As String)
       Dim i As Integer, c As Integer
       Dim StrBuff As String
       
       If Not CASE_SENSITIVE_PASSWORD Then
          strPwd = UCase$(strPwd)
       End If
    
       'Decrypt string
       If Len(strPwd) Then
          For i = 1 To Len(strText)
              c = Asc(Mid$(strText, i, 1))
              c = c - Asc(Mid$(strPwd, (i Mod Len(strPwd)) + 1, 1))
              StrBuff = StrBuff & Chr$(c And &HFF)
          Next i
        Else
            StrBuff = strText
        End If
        F_DecryptText = StrBuff
End Function
Rem ************************************************************************

Rem *** VERIFIQUE SE O ARQUIVO INFORMADO EXISTE *************************************************************************************************************************************************************************************************************************************************
Public Function F_IsFileExist(argPath As String)
        On Error GoTo errF_ArquivoExiste
        
        If Trim(argPath) = vbNullString Then
           S_ErroBox "Esta vazio o parametro", _
                         "O parametro que indica o caminho do arquivo esta vazio.", _
                         "Controle de Segurança."
           F_IsFileExist = False
       ElseIf Dir$(argPath) = vbNullString Then
              S_ErroBox "O arquivo informado no caminho << " & argPath & " >>, não existe...", _
                            "Verifique por vias externas (windows explorer) se o arquivo está no caminho informado.  Caso realmente não exista volte o backup ou acione o seu suporte técnico." & _
                            vbCrLf & "Sem o arquivo na qual o sistema necessita é impossivel continuar.  O Sistema acionou o abordo automatico para assegurar a integridade do sistema.", _
                            "Controle de Segurança."
              F_IsFileExist = False
       Else
           F_IsFileExist = True
       End If
       
       Exit Function
       
errF_ArquivoExiste:
                  If Err.Number = 52 Then
                     S_ErroBox "Sem Comunicação... ", _
                                   "Não existe comunicação com o banco de dados.  Verifique se você está em rede !", _
                                   "Falha externa..."
                     End
                  End If
End Function
Rem ********************************************************************************************************************************************************************************************************************************************************************************************

Rem *** FOUND THE IN FILES ALL FOLDER CURRENT ***
Public Function F_LocationDatabase(aFolder As Folder, aFiles As String) As Boolean
       Dim Files As File
       Dim SubFolder As Folder
       Dim lFound As Boolean
       
       For Each Files In aFolder.Files
           If UCase(Files.Name) = UCase(aFiles) Then
              MsgBox "Encontrado..." & vbCrLf & "A nova rota é: " & aFolder & "\" & aFiles, _
                      vbExclamation, _
                     "Rota Alternativa..."
                     
              S_WriteINI App.Path & "\Inicializador.ini", "Path", "DataBase", aFolder & "\" & aFiles
              lFound = True
              
              'Path
              Let IniPathDataBase = aFolder & "\" & aFiles
              Let IniPathStructureReport = aFolder & "\Report"
           End If
           S_Message "Pesquisando em: " & Files.Name
           
           If lFound Then Exit For
       Next
       
'       If Not lFound Then
'          S_ErroBox "Não houve localização na rota alternativa...", _
'                    "Restaure o backup.", _
'                    "Rota Alternativa Invalida..."
'       End If
'
       S_EndOFMessage
       F_LocationDatabase = lFound
End Function
Rem *****************************************

Rem *** FUNCTION TO CHANGE THE IN COMMA TO POINT ***
Public Function F_ChangePoint(aValue As String)
       On Error GoTo errChangePoint
       Dim lTemp

       lTemp = Left(aValue, InStr(1, aValue, ",") - 1) & "." & Right(aValue, Len(aValue) - InStr(1, aValue, ","))
       F_ChangePoint = lTemp
       
errChangePoint:
              Exit Function
End Function
Rem *************************************************

Rem *** MAKE NUMBER IMPAR OR PAR ****
Public Function F_EImpar(ByVal iNum As Long) As Boolean
         F_EImpar = (iNum Mod 2)
End Function
Rem *****************************

Rem *** TRANSFORM FOR ZERO IN THE LEFT ***
Public Function F_Zero(aValue As String, aHome As Integer)
       F_Zero = Right$(String$(aHome, "0") & Trim(aValue), aHome)
End Function
Rem **************************************

Rem *** EXCLUDE IN THE REGISTER ***
Public Function F_ExcludeRegister(argTable As String, argID As Integer, argFieldID As String) As Boolean
       'Error GoTo GoF_ExcludeRegister
         
       If Trim(argTable) = vbNullString Or argID = 0 Then GoTo GoF_ExcludeRegister
         
       CnnConexao.Execute "Update " & argTable & " Set " & argTable & ".FlagExclusao=True, " & _
                          argTable & ".LoginExclusao='" & pUsuarioLogado & "', " & argTable & ".DataExclusao=#" & Date & _
                          "#, " & argTable & ".HoraExclusao=#" & time & _
                          "# Where " & argTable & ".ID_" & argFieldID & "=" & argID, iRecordsAffected, adExecuteNoRecords
       F_ExcludeRegister = True
       Exit Function
                                                        
GoF_ExcludeRegister:
                    F_ExcludeRegister = False
End Function
Rem ***************************

Rem *** EXCLUDE IN THE REGISTER ***
Public Function F_ExcludeInTable(argTable As String, argFields As String, argID As Long) As Boolean
       On Error GoTo GoF_ExcludeRegister
       
       If Trim(argTable) = vbNullString Or argID = 0 Then GoTo GoF_ExcludeRegister
         
       CnnConexao.Execute "Update " & argTable & " Set " & argTable & ".FlagExclusao=True, " & _
                          argTable & ".LoginExclusao='" & pUsuarioLogado & "', " & argTable & ".DataExclusao=#" & Date & _
                          "#, " & argTable & ".HoraExclusao=#" & time & _
                          "# Where " & argTable & "." & argFields & "=" & argID, iRecordsAffected, adExecuteNoRecords
       F_ExcludeInTable = True
       Exit Function
                                                        
GoF_ExcludeRegister:
                    F_ExcludeInTable = False
End Function
Rem ***************************

Rem *** VALUE OF COEFICIENTE ***********************
Public Function F_Coeficiente(argCalculo As String) As Currency
       On Error GoTo GoF_Coeficiente
       
        Dim ValueCalculo As Currency
        Dim NroValue As String
        Dim DivisorDeCem As Double
        Dim CountForCoeficiente As Integer
        
        Let ValueCalculo = 1
        Let DivisorDeCem = 1
        If Trim(argCalculo) = vbNullString Then GoTo GoF_Coeficiente
        For CountForCoeficiente = 1 To Len(argCalculo)
             If Mid$(argCalculo, CountForCoeficiente, 1) = "+" Then
                Let ValueCalculo = ValueCalculo * (100 - Val(NroValue))
                Let DivisorDeCem = DivisorDeCem * 100
                Let NroValue = vbNullString
             Else
                Let NroValue = NroValue & Mid$(argCalculo, CountForCoeficiente, 1)
             End If
        Next
        F_Coeficiente = Round(ValueCalculo / (DivisorDeCem / 100), 3)
        Exit Function
         
GoF_Coeficiente:
             F_Coeficiente = 0
End Function
Rem *********************************************

Rem *** AUTO COMPLETAR COMBO *************************************
'Função de auto busca em combobox comum
Public Function F_ComboAutoComplete(argCombo As ComboBox, argTecla As Integer)
       Dim cb As Long
       Dim FindString As String
    
       If argTecla < 32 Or argTecla > 127 Then Exit Function
       If argCombo.SelLength = 0 Then
          FindString = argCombo.Text & Chr$(argTecla)
       Else
          FindString = Left$(argCombo.Text, argCombo.SelStart) & Chr$(argTecla)
       End If
       cb = SendMessage(argCombo.hwnd, CB_FINDSTRING, -1, ByVal FindString)
       If cb <> CB_ERR Then
          argCombo.ListIndex = cb
          argCombo.SelStart = Len(FindString)
          argCombo.SelLength = Len(argCombo.Text) - argCombo.SelStart
       End If
End Function
Rem **************************************************************

Rem *** RETORNA A SEMANA POR EXTENSO ***
Public Function F_Week(aDate As Date, aWeek As Boolean) As String
       Dim Semana As String
       
       Select Case Weekday(aDate)
              Case 1: Semana = "Domingo"
              Case 2: Semana = "Segunda-feira"
              Case 3: Semana = "Terça-feira"
              Case 4: Semana = "Quarta-feira"
              Case 5: Semana = "Quinta-feira"
              Case 6: Semana = "Sexta-feira"
              Case 7: Semana = "Sabado"
       End Select
       
       F_Week = IIf(aWeek, Left$(Semana, 3), Semana)
End Function
Rem ************************************

Rem *** CORRIGI A DATA PARA ANTES E DEPOIS DO FERIADO OU FINAL DE SEMANA ***
Public Function F_NewDate(aDate As Date, aMove As String) As Date
       Dim NewDate As Date
       Dim DoExecute As Boolean
       
       Let DoExecute = True
       NewDate = aDate
       Do While DoExecute
          Select Case aMove
                 Case "+": NewDate = NewDate + 1
                 Case "-": NewDate = NewDate - 1
          End Select
          
         If Not Is_Holidays(CVDate(NewDate)) Then DoExecute = False
       Loop
       
       F_NewDate = NewDate
End Function
Rem ************************************************************************

Rem *** FINAL DE SEMANA ********************************************
Public Function F_EndOFWeek(aData As Date, aMove As String) As Date
       Dim NewDate As Date
       Dim DoExecute As Boolean
       
       Let DoExecute = True
       NewDate = aData
       If Weekday(aData) = 7 Or Weekday(aData) = 1 Then
          Do While DoExecute
             Select Case aMove
                    Case "+": NewDate = NewDate + 1
                    Case "-": NewDate = NewDate - 1
             End Select
             
             DoExecute = False
          Loop
       End If
       
       F_EndOFWeek = NewDate
End Function
Rem ***************************************************************

Rem *** RETURN THE LAST DAY THE MONTH ************
Public Function F_LastDateOfMonth(argDate As Date) As Date
        Dim NextDay As Integer
        Dim FlagBisexto As Boolean
         
        'verifica se ano é bisexto
        FlagBisexto = (CDate("31/12/" & Str(Year(Date))) - CDate("01/01/" & Str(Year(Date)))) = 366
        
        Let NextDay = Choose(Month(argDate), 31, IIf(FlagBisexto, 29, 28), 31, 30, 31, 30, 31, 31, 30, 31, 30, 31)
        F_LastDateOfMonth = CVDate(CStr(NextDay) & "/" & CStr(Month(argDate)) & "/" & CStr(Year(argDate)))
End Function
Rem ******************************************

Rem *** TRANSPORMA A DATA EM DATA EXTENTIDA **********************************************
Public Function F_DateExtenso(data As Date) As String
       Dim FormatData As String
       
       Let FormatData = Format(data, "Long Date")
       F_DateExtenso = "São Paulo, " + Right(FormatData, Len(FormatData) - InStr(FormatData, ","))
End Function
Rem **************************************************************************************

Rem *** FUNCTION IN THE ERR ***
Public Function F_Err(aNroErr As Variant, argModulo As String, argFormulario As String) As Integer
       On Error GoTo errError

       '0 Resume Next
       '1 Resume
       '2 Exit Sub/Function
       '3 end
       
       Dim sAtention As String
       Dim sSoluction As String
       Dim sTitule As String
       Dim xResposta As Integer
       Dim loFileNumber As Integer
       Dim loPath As String

       Select Case aNroErr
                Case 3005
                        Let sAtention = "Nome do banco de dados não é um nome de banco de dados válido."
                        Let sSoluction = "O arquivo indicao para ser aberto como banco de dados não é valido." & vbCrLf & _
                                              "Solicite o auxilio do seu suporte."
                        Let sTitule = "Formato de Banco de dados Desconhecido."
                        Let xResposta = cErrEnd
                Case 3006
                        Let sAtention = "Banco de dados está exclusivamente."
                        Let sSoluction = "O banco de dados está indica com abertura exclusiva para outra máquina e/ou servidor." & vbCrLf & _
                                              "Solicite ao seu suporte de Rede a liberação doo banco de dados na Rede."
                        Let sTitule = "Banco de dados aberto em modo Exclusivo."
                        Let xResposta = cErrEnd
                Case 3008
                        Let sAtention = "Tabela aberta Exclusivamente."
                        Let sSoluction = "A Tabela esta aberta excluvisamente bloqueando sua abertura no momento." & vbCrLf & _
                                              "Verifique se existe alguma máquina fazendo manutenção exclusiva em algum modulo do sistema."
                        Let sTitule = "Tabela aberta em modo Exclusivo."
                        Let xResposta = cErrEnd
                Case 3009
                        Let sAtention = "Tabela não pode ser fechada."
                        Let sSoluction = "A Tabela não pode ser fechada pois esta aberta em outra máquina mo mode exclusivo." & vbCrLf & _
                                              "Solicite ao usuário que esta com a tabela aberta exclusivamente que feche imediatamente."
                        Let sTitule = "Tabela aberta em modo Exclusivo."
                        Let xResposta = cErrResume
                Case 3010
                        Let sAtention = "Tabela já existe."
                        Let sSoluction = "A Tabela pedida para ser criada já existe no banco de dados." & vbCrLf & _
                                              "Informe outro nome para que criação seja feita."
                        Let sTitule = "Tabela já existe no banco de dados."
                        Let xResposta = cErrResume
                Case 3015
                        Let sAtention = "Chave Índice não confere com a Tabela."
                        Let sSoluction = "A chave de Índice informe não confere com a chave atual na Tabela aberta." & vbCrLf & _
                                              "Verifique se esta utilizado o procedimento correto.."
                        Let sTitule = "Chave de Índice não confere."
                        Let xResposta = cErrResume
                Case 3019
                        Let sAtention = "Operação inválida sem índice atual."
                        Let sSoluction = "Não foi informado o índice atual para iniciar localizações no banco de dados." & vbCrLf & _
                                              "Informe a chave que busca para iniciar a localização."
                        Let sTitule = "Operação sem índice."
                        Let xResposta = cErrResume
                Case 3020
                        Let sAtention = "Gravação ou Alteração sem procedimento interno."
                        Let sSoluction = "Foi solicitado pelo usuário a gravação e/ou alteração, porém o sistema não encontrou o procedimento interno para esta operação." & vbCrLf & _
                                              "Esta é uma falha interna que somente o suporte poderá corrigir.."
                        Let sTitule = "Gravação e/ou Alteração sem procedimento"
                        Let xResposta = cErrResume
                Case 3021
                        Let sAtention = "Nenhum registro atual"
                        Let sSoluction = "Nenhum existe nenhum erro na tabela atual." & vbCrLf & _
                                              "Esta tabela encontra-se vazia ou seus registro forão todos excluido.  Inclua novos registros."
                        Let sTitule = "Nenhum registro atual."
                        Let xResposta = cErrResume
                Case 3022
                        Let sAtention = "Chave duplicadas."
                        Let sSoluction = "A informação que esta tentado gravar e/ou alterar esta com sua chave duplicata.  A chave é o código interno do registro e deve ser único.." & vbCrLf & _
                                              "Verifique se não foi restaurado o backup sem critério e ocasionou duplicação de chaves internas.."
                        Let sTitule = "Índice, chaves e relacionamento duplicados."
                        Let xResposta = cErrResume
                Case 3023
                        Let sAtention = "Adição ou Alteração já aplicados."
                        Let sSoluction = "O registro atual foi adicionado e/ou alterado no bano de dados.." & vbCrLf & _
                                              "Não há necessitade de aplicar nova gravação ou alteração a este registro, ele esta salvo."
                        Let sTitule = "Adição ou Alteração já aplicados."
                        Let xResposta = cErrResume
                Case 3034
                        Let sAtention = "Comando RoolBackup sem BeginTrans."
                        Let sSoluction = "Os comando Commit ou RoolBack foram solicitados porém não existe o inicializador BeginTrans." & vbCrLf & _
                                              "Este é um erro fatal interno que somente o suporte poderá corrigir.  Solicite-o."
                        Let sTitule = "Commit ou Rollback sem BeginTrans."
                        Let xResposta = cErrResume
                Case 3036
                        Let sAtention = "Banco de dados atingiu o tamanho máximo."
                        Let sSoluction = "O banco de dados atingiu o tamanho máximo para armazenar informações. Faz um backup e otimize o sistema.." & vbCrLf & _
                                              "Há necessidade de fazer as operações de backup e otimização para evitar futuras perdas."
                        Let sTitule = "Banco de dados atingiu o tamanho máximo."
                        Let xResposta = cErrResume
                Case 3037
                        Let sAtention = "Não podem abrir quaiquer tabela ou consultas."
                        Let sSoluction = "Não há como abrir mais tabela ou consultas no banco.   Pode estar faltando memória, espaço em disco." & vbCrLf & _
                                              "Verifique se sua máquina tem possibilidades técnicas para rodar este sistema."
                        Let sTitule = "Não podem abrir quaiquer tabela ou consultas."
                        Let xResposta = cErrResume
                Case 3040
                        Let sAtention = "Disco erro de I/O durante leitura."
                        Let sSoluction = "O disco onde se encontra o banco de dados não permite Leitura/Gravação." & vbCrLf & _
                                              "Verifique se existe permissões na rede para este máquina ou se houve mudanças no tipo de arquivo do banco de dados.  Solicite o seu suporte de REDE."
                        Let sTitule = "Disco erro de I/O durante leitura."
                        Let xResposta = cErrResume
                Case 3044
                        Let sAtention = "Não é um caminho válido."
                        Let sSoluction = "O caminho indicado não e válido.  Pode não existir, não ter permissão." & vbCrLf & _
                                              "Verifique usando o Windows Explorer o que ocorreu com o caminho indicado.  Informe outro que seja válido."
                        Let sTitule = "Não é um caminho válido."
                        Let xResposta = cErrResume
                Case 3046
                        Let sAtention = "Não salvo, fechado por outro usuário."
                        Let sSoluction = "O registro aberto foi salvo por outro usuário aberto na mesma instância." & vbCrLf & _
                                              "Verifique quem esta utilizando o mesmo módulo do sistema."
                        Let sTitule = "Não salvo, fechado por outro usuário."
                        Let xResposta = cErrResume
                Case 3027
                        Let sAtention = "Banco de dados ou objeto é somente de leitura."
                        Let sSoluction = "O registro aberto não pode ser gravado e/ou alterado pois o banco de dados foi aberto em modo de somente leitura." & vbCrLf & _
                                              "Saia do sistema, e entre sem modo de somente leitura.  Verifique se houve bloqueio da sua rede."
                        Let sTitule = "Banco de dados ou objeto é somente de leitura."
                        Let xResposta = cErrResume
                Case 3158
                        Let sAtention = "Não salvo, fechado por outro usuário."
                        Let sSoluction = "O registro aberto foi salvo por outro usuário aberto na mesma instância." & vbCrLf & _
                                              "Verifique quem esta utilizando o mesmo módulo do sistema."
                        Let sTitule = "Não salvo, fechado por outro usuário."
                        Let xResposta = cErrResume
                Case 3167
                        Let sAtention = "Registro esta apagado."
                        Let sSoluction = "O registro solicitado esta marcado como apagado." & vbCrLf & _
                                              "Para devolve-lo ao sistema utilize a opção Ferramentas ->Otimizar ->ReAtivar Registros."
                        Let sTitule = "Registro esta apagado."
                        Let xResposta = cErrResume
                Case 3186
                        Let sAtention = "Não salvo, fechado por outro usuário."
                        Let sSoluction = "O registro aberto foi salvo por outro usuário aberto na mesma instância." & vbCrLf & _
                                              "Verifique quem esta utilizando o mesmo módulo do sistema."
                        Let sTitule = "Não salvo, fechado por outro usuário."
                        Let xResposta = cErrResume
                Case 3187
                        Let sAtention = "Sem Leitura, fechado por outro usuário."
                        Let sSoluction = "O registro não pode ser Lido pois foi fechado por outro usuário aberto na mesma instância." & vbCrLf & _
                                              "Verifique quem esta utilizando o mesmo módulo do sistema."
                        Let sTitule = "Sem Leitura, fechado por outro usuário."
                        Let xResposta = cErrResume
                Case 3188
                        Let sAtention = "Sem Atualizar, fechado por outro usuário."
                        Let sSoluction = "O registro não pode ser Atualizado pois foi fechado por outro usuário aberto na mesma instância." & vbCrLf & _
                                              "Verifique quem esta utilizando o mesmo módulo do sistema."
                        Let sTitule = "Sem atualizar, fechado por outro usuário."
                        Let xResposta = cErrResume
                Case 3189, 3260, 3261
                        Let sAtention = "Tabela aberta em modo exclusiva por outro usuário."
                        Let sSoluction = "Nenhuma operação poderá ser feita na tabela aberta em modo exclusivo por outro usuário." & vbCrLf & _
                                              "Peça ao usuário que abrir em modo excluivo para que feche esta modalidade de abertura."
                        Let sTitule = "Tabela aberta em modo exclusiva por outro usuário."
                        Let xResposta = cErrResume
                Case 3197
                        Let sAtention = "Atualização travou."
                        Let sSoluction = "A operação foi parada por soliticação externa." & vbCrLf & _
                                              "verifique se existe algum procedimento rodando juntamente com o sistema na sua máquina."
                        Let sTitule = "Atualização travou."
                        Let xResposta = cErrResume
                Case 3356
                        Let sAtention = "Banco de dados fechado."
                        Let sSoluction = "A operação foi parada porque o banco de dados não esta mais aberto." & vbCrLf & _
                                              "Verifique se existe algum procedimento rodando juntamente com o sistema na sua máquina."
                        Let sTitule = "Banco de dados fechado."
                        Let xResposta = cErrResume
                Case 3107, 3108, 3109, 3110, 3111, 3112
                        Let sAtention = "Operações proibidas."
                        Let sSoluction = "Não pode Adicionar, Alterar, Deletar, Criar e Ler, pois o banco de dados e/ou a tabela foram aberto em modo exclusivo.." & vbCrLf & _
                                              "Verifique em qual máquina o sistema encontra-se aberto em modo exclusivo.."
                        Let sTitule = "Operações proibidas."
                        Let xResposta = cErrResume
                Case 380
                        Let sAtention = "Valor invalido para esta propriedade"
                        Let sSoluction = "Existe um campo, cuja o valor não é invalido para este." & vbCrLf & _
                                              "Se houve uma carga externa para o banco alguma informação veio invalida." & vbCrLf & _
                                              "Caso não consiga resolver, solicite o auxilio do seu suporte."
                        Let sTitule = "Informação invalida para o campo"
                        Let xResposta = cErrResumeNext
                Case 3045
                        Let sAtention = "Base de dados Travada"
                        Let sSoluction = "Deve estar aberta em outra máquina em modulo Exclusivo ou Danificada."
                        Let sTitule = "Banco de Dados"
                        Let xResposta = cErrEnd
                Case 3705
                        Let sAtention = "Operação não permitida quando o objeto está aberto."
                        Let sSoluction = "Houve uma falha interna que não permitiu fechar as TABELA abertas. Somente o seu suporte poderá resolver."
                        Let sTitule = "Banco de Dados"
                        Let xResposta = cErrExit
                Case -2147467259
                        Let sAtention = "Algum campo não aceita uma seqüência de caracteres de comprimento nulo."
                        Let sSoluction = "Verifique na entrada de dados o que faltou ou se colocou a mais."
                        Let sTitule = "Banco de Dados"
                        Let xResposta = cErrExit
                Case Else
                        Let sAtention = "Erro não localizado no catalogo de erros"
                        Let sSoluction = "Solicite suporte do seu fornecedor, informando falha sem descrição."
                        Let sTitule = "Banco de Dados"
                        Let xResposta = cErrExit
       End Select
       
       S_ErroBox sAtention, sSoluction, sTitule
       F_Err = xResposta

       If IniRegisterFileLog Then
          S_Message "Escrevendo Erro no Log..."
                          Let loFileNumber = FreeFile
                          Let loPath = App.Path & "\LDErros.Err"
                          Open loPath For Output Shared As #loFileNumber
                          Write #loFileNumber, " "
                          Write #loFileNumber, "Data da Ocorrencia do Erro: " & CVDate(Date)
                          Write #loFileNumber, "Hora da Ocorrencia do Erro: " & time
                          Write #loFileNumber, "Numero....................: " & Str(aNroErr)
                          Write #loFileNumber, "Descrição.................: " & sAtention
                          Write #loFileNumber, "Objeto Fonte do Erro......: " & argFormulario
                          Write #loFileNumber, "Módulo de Ocorrência.....: " & argModulo
                          Write #loFileNumber, "___________________________" & argModulo
                
                          Close #loFileNumber
       End If

       S_EndOFMessage
       Exit Function

errError:
       S_ErroBox "Falha no mecânismo de tratamento de erro.", _
                     "Houve um erro fatal no mecânismo de erro que impossibilitou a escrita no arquivo LD.Err. Solicite um avaliação pelo seu fornecedor...", _
                     "Falha de Mecânismo..."
       Exit Function
End Function
Rem ****************************

Rem *** RETORNA O TIPO DO CAMPO ***
Public Function F_FieldType(intType As Integer) As String
         Select Case intType
                Case adArray: F_FieldType = "(DBTYPE_ARRAY)"
                Case adBigInt: F_FieldType = "(DBTYPE_I8)"
                Case adBinary: F_FieldType = "(DBTYPE_BYTES)"
                Case adBoolean: F_FieldType = "(DBTYPE_BOOL)"
                'Case adByRef: F_FieldType = "(DBTYPE_BYREF)"
                Case adBSTR: F_FieldType = "(DBTYPE_BSTR)"
                Case adChar: F_FieldType = "(DBTYPE_STR)"
                Case adCurrency: F_FieldType = "(DBTYPE_CY)"
                Case adDate: F_FieldType = "(DBTYPE_DATE)"
                Case adDBDate: F_FieldType = "(DBTYPE_DBDATE)"
                Case adDBTime: F_FieldType = "(DBTYPE_DBTIME)"
                Case adDBTimeStamp: F_FieldType = "(DBTYPE_DBTIMESTAMP)"
                Case adDecimal: F_FieldType = "(DBTYPE_DECIMAL)"
                Case adDouble: F_FieldType = "(DBTYPE_R8)"
                Case adEmpty: F_FieldType = "(DBTYPE_EMPTY)"
                Case adError: F_FieldType = "(DBTYPE_ERROR)"
                Case adGUID: F_FieldType = "(DBTYPE_GUID)"
                Case adIDispatch: F_FieldType = "(DBTYPE_IDISPATCH)"
                Case adInteger: F_FieldType = "(DBTYPE_I4)"
                Case adIUnknown: F_FieldType = "(DBTYPE_IUNKNOWN)"
                Case adLongVarBinary: F_FieldType = "(DBTYPE_STRING)"
                Case adLongVarChar: F_FieldType = "(DBTYPE_STRING)"
                Case adLongVarWChar: F_FieldType = "(DBTYPE_STRING)"
                Case adNumeric: F_FieldType = "(DBTYPE_NUMERIC)"
                Case adSingle: F_FieldType = "(DBTYPE_R4)"
                Case adSmallInt:  F_FieldType = "(DBTYPE_I2)"
                Case adTinyInt: F_FieldType = "(DBTYPE_I1)"
                Case adUnsignedBigInt: F_FieldType = "(DBTYPE_UI8)"
                Case adUnsignedInt: F_FieldType = "(DBTYPE_UI4)"
                Case adUnsignedSmallInt: F_FieldType = "(DBTYPE_UI2)"
                Case adUnsignedTinyInt: F_FieldType = "(DBTYPE_UI1)"
                Case adUserDefined: F_FieldType = "(DBTYPE_UDT)"
                Case adVarBinary: F_FieldType = vbNullString
                Case adVarChar: F_FieldType = "(DBTYPE_STRING)"
                Case adVariant: F_FieldType = "(DBTYPE_VARIANT)"
                'Case adVector:  F_FieldType = "(DBTYPE_VECTOR)"
                Case adVarWChar: F_FieldType = "(DBTYPE_STRING)"
                Case adWChar: F_FieldType = "(DBTYPE_WSTR)"
                Case Else
                     F_FieldType = "(DBTYPE_STRING)"
         End Select
End Function
Rem *******************************

Rem *** FILTRA OS CAMPOS DE RECORDSET ***
'Public Function F_FilterFieldsRST(rstTemp As ADODB.Recordset, strCampo As String, strcriterio As String) As ADODB.Recordset
Public Function F_FilterFieldsRST(rstTemp As ADODB.Recordset, argSentenca As String) As ADODB.Recordset
       rstTemp.Filter = argSentenca
       Set F_FilterFieldsRST = rstTemp
End Function
Rem *************************************

Rem *** RETORNA O PRÓXIMO CAMPO NÚMERICO DO CÓDIGO ***
Public Function F_NextCode(argTable As String, argFieldsID As String) As Integer
    On Error Resume Next

        Dim rstConsulta As New ADODB.Recordset
        Dim SqlViewConsulta As String
        
        Let SqlViewConsulta = "Select Max(" & argFieldsID & ") as Proximo From " & argTable
        Set rstConsulta = CreateObject("ADODB.Recordset")
        Set rstConsulta.ActiveConnection = CnnConexao
             rstConsulta.Open SqlViewConsulta, , adOpenForwardOnly, adLockReadOnly
        With rstConsulta
             If .RecordCount > 0 Then
                .MoveFirst: .MoveLast
                F_NextCode = !Proximo + 1
             Else
                F_NextCode = 1
             End If
         End With
End Function
Rem **************************************************

Rem *** RETORNA SE O EXISTE O BLOQUEIO ***
Public Function F_LockClient(argID As Integer, argLock As Integer, Optional argValue = 0) As Boolean

       Exit Function
       
       On Error GoTo GoF_LockCliente
       
       Dim rstLockClient As New ADODB.Recordset
       Dim cmdLockClient As New ADODB.Command
       
       Set cmdLockClient.ActiveConnection = CnnConexao
           cmdLockClient.CommandText = "SPVendas_ReturnBloqueioCliente"
       Set rstLockClient = cmdLockClient.Execute(, Array(argID, argLock), adCmdStoredProc)
       With rstLockClient
            Select Case argLock
                   Case 3
                        F_LockClient = .RecordCount > 0
                        .Close
                        Set rstLockClient = Nothing
                        Set cmdLockClient = Nothing
                   Case 5
                       If .RecordCount > 0 And argValue > 0 Then
                          F_LockClient = CDbl(argValue) > !LimiteCredito
                       End If
            End Select
       End With
       Exit Function
       
GoF_LockCliente:
        If IniRegisterSuportEmailErr Then
            S_ErroBoxEmail "Houve uma falha no desbloqueador do cliente", _
                           "O sistema esta notificando o suporte via e-mail", _
                           "Validação de bloqueio", "F_LockCliente", Err.Number
        Else
            S_ErroBox "Houve uma falha no desbloqueador do cliente", _
                      "Para evitar o bloqueio sem verificação o sistema fez a liberação.  Certifique manualmente o bloqueio", _
                      "Validação de bloqueio"
        End If
        F_LockClient = True
End Function
Rem **************************************

Rem *** RETORNA QUALQUER CAMPO COM INFORMAÇÃO DE QUALQUER TABELA ************************************************
Public Function F_IDesire(argTable As String, argFields As String, argKey As String, argID As Integer) As Variant
       On Error GoTo GoF_IDesire
       
       Dim rstTable As New ADODB.Recordset
       Dim SqlTable As String
       
       If Trim(argTable) = vbNullString Or Trim(argFields) = vbNullString Or Trim(argKey) = vbNullString Then
          F_IDesire = vbNullString
       End If
       
       Let SqlTable = "Select " & argTable & "." & argFields & _
                      " From " & argTable & _
                      " Where (((" & argTable & ".FlagExclusao)=False) and (" & argTable & "." & argKey & ")=" & argID & ")"
                      
       rstTable.Open SqlTable, , adOpenForwardOnly, adLockReadOnly
       With rstTable
            If .RecordCount > 0 Then
               F_IDesire = .Fields(0)
            Else
               F_IDesire = vbNullString
            End If
       End With
       Exit Function
       
GoF_IDesire:
        If IniRegisterSuportEmailErr Then
            S_ErroBoxEmail "Houve uma falha ao montar a sequência SQL", _
                           "O sistema esta notificando o suporte via e-mail", _
                           "Validação de Retorno", "F_IDesire", Err.Number
        Else
            S_ErroBox "Houve uma falha ao montar a sequência SQL", _
                      "Contate o seu suporte para a solução deste problema", _
                      "Validação de Retorno"
        End If
        F_IDesire = vbNullString
End Function
Rem *************************************************************************************************************

Rem *** CONTROLA A MOVIMENTACAO DO REGISTRO *******************************************************************************************
Public Function F_MoveRegister(Tabela As Recordset, Index, aForm As Form) As Boolean
       On Error GoTo move_erro
       
       Dim Flag As Boolean
       Let Flag = True
       
       If Tabela.BOF And Tabela.EOF Then
           S_ErroBox "Não existe Informação no Arquivo", _
                     "Adicione informações via cadastro.", _
                     "Controle de Navegação de Registros."
           F_MoveRegister = False
           Exit Function
       End If
       
       'aForm.ToolBarMenu.Buttons(1).Enabled = True
       'aForm.ToolBarMenu.Buttons(2).Enabled = True
       'aForm.ToolBarMenu.Buttons(3).Enabled = True
       'aForm.ToolBarMenu.Buttons(4).Enabled = True
       
       Select Case Index
              Case MOVE_FIRST
                   If Tabela.RecordCount > 0 Then
                      Tabela.MoveFirst
                      'aForm.ToolBarMenu.Buttons(1).Enabled = False
                      'aForm.ToolBarMenu.Buttons(2).Enabled = False
                   End If
              Case MOVE_PREVIOUS
                   If Tabela.BOF Then
                      S_ErroBox "Atingiu o inicio do Arquivo", _
                               "Navegue sentido Final...", _
                               "Controle de Navegação de Registros."
                      Tabela.MoveFirst
                      'aForm.ToolBarMenu.Buttons(1).Enabled = False
                      'aForm.ToolBarMenu.Buttons(2).Enabled = False
                      Let Flag = False
                   Else
                      Tabela.MovePrevious
                   End If
              Case MOVE_NEXT
                   If Tabela.RecordCount > 0 Then
                      If Tabela.EOF Then
                         S_ErroBox "Atingiu o fim do Arquivo", _
                                  "Navegue sentido Inicio...", _
                                  "Controle de Navegação de Registros."
                         Tabela.MoveFirst
                         'aForm.ToolBarMenu.Buttons(3).Enabled = False
                         'aForm.ToolBarMenu.Buttons(4).Enabled = False
                         Let Flag = False
                      Else
                         Tabela.MoveNext
                      End If
                   End If
              Case MOVE_LAST
                   If Tabela.RecordCount > 0 Then
                      Tabela.MoveLast
                      'aForm.ToolBarMenu.Buttons(3).Enabled = False
                      'aForm.ToolBarMenu.Buttons(4).Enabled = False
                   End If
       End Select
       
       If Tabela.BOF Then
          S_ErroBox "Atingiu o fim do Arquivo", _
                    "Navegue sentido Inicio...", _
                    "Controle de Navegação de Registros."
          Let Flag = False
       ElseIf Tabela.EOF Then
              S_ErroBox "Atingiu o fim do Arquivo", _
                        "Navegue sentido Inicio...", _
                        "Controle de Navegação de Registros."
             Let Flag = False
       End If
       F_MoveRegister = Flag
       S_EndOFMessage
  
move_erro:
End Function

Rem *** CONTROLA A MOVIMENTACAO DO REGISTRO *******************************************************************************************
Public Function F_NavigateRegister(argTable As Recordset, Index, argForm As Form) As Boolean
       On Error GoTo move_erro
       
       Dim Flag As Boolean
       Let Flag = True
       
       If argTable.BOF And argTable.EOF Then
           S_ErroBox "Não existe Informação no Arquivo", _
                     "Adicione informações via cadastro.", _
                     "Controle de Navegação de Registros."
           F_NavigateRegister = False
           Exit Function
       End If
       
       'argForm.mcroundbuttonMenu(1).Enabled = True
       'argForm.mcroundbuttonMenu(2).Enabled = True
       'argForm.mcroundbuttonMenu(3).Enabled = True
       'argForm.mcroundbuttonMenu(4).Enabled = True
       
       Select Case Index
              Case MOVE_FIRST
                   If argTable.RecordCount > 0 Then
                      argTable.MoveFirst
                      'argForm.mcroundbuttonMenu(1).Enabled = False
                      'argForm.mcroundbuttonMenu(2).Enabled = False
                   End If
              Case MOVE_PREVIOUS
                   If argTable.BOF Then
                      S_ErroBox "Atingiu o inicio do Arquivo", _
                               "Navegue sentido Final...", _
                               "Controle de Navegação de Registros."
                      argTable.MoveFirst
                      'argForm.mcroundbuttonMenu(1).Enabled = False
                      'argForm.mcroundbuttonMenu(2).Enabled = False
                      Let Flag = False
                   Else
                      argTable.MovePrevious
                   End If
              Case MOVE_NEXT
                   If argTable.RecordCount > 0 Then
                      If argTable.EOF Then
                         S_ErroBox "Atingiu o fim do Arquivo", _
                                  "Navegue sentido Inicio...", _
                                  "Controle de Navegação de Registros."
                         argTable.MoveFirst
                         'argForm.mcroundbuttonMenu(3).Enabled = False
                         'argForm.mcroundbuttonMenu(4).Enabled = False
                         Let Flag = False
                      Else
                         argTable.MoveNext
                      End If
                   End If
              Case MOVE_LAST
                   If argTable.RecordCount > 0 Then
                      argTable.MoveLast
                      'argForm.mcroundbuttonMenu(3).Enabled = False
                      'argForm.mcroundbuttonMenu(4).Enabled = False
                   End If
       End Select
       
       If argTable.BOF Then
          S_ErroBox "Atingiu o fim do Arquivo", _
                    "Navegue sentido Inicio...", _
                    "Controle de Navegação de Registros."
          Let Flag = False
       ElseIf argTable.EOF Then
              S_ErroBox "Atingiu o fim do Arquivo", _
                        "Navegue sentido Inicio...", _
                        "Controle de Navegação de Registros."
             Let Flag = False
       End If
       F_NavigateRegister = Flag
       S_EndOFMessage
       Exit Function
  
move_erro:
   'FerErros.Show
   'Exit Sub
End Function
Rem **************************************************************************************************************************************

Rem *** NEW MONTH FOR DATE ***
Public Function F_NewMonth(argDate As Date) As Date
        On Error Resume Next
        
        Dim FlagBisexto As Boolean
         
        'verifica se ano é bisexto
        FlagBisexto = (CDate("31/12/" & Str(Year(Date))) - CDate("01/01/" & Str(Year(Date)))) = 366
        F_NewMonth = argDate + Choose(Month(argDate), 31, IIf(FlagBisexto, 29, 28), 31, 30, 31, 30, 31, 31, 30, 31, 30, 31)
End Function
Public Function F_ValueExtensive(numero As Currency) As String
       If numero > 999999.99 Then F_ValueExtensive = "Número fora dos padrões válidos !": Exit Function
       
       Unidade(1) = "um"
       Unidade(2) = "dois"
       Unidade(3) = "tres"
       Unidade(4) = "quatro"
       Unidade(5) = "cinco"
       Unidade(6) = "seis"
       Unidade(7) = "sete"
       Unidade(8) = "oito"
       Unidade(9) = "nove"
       Dezena(0) = "dez"
       Dezena(1) = "onze"
       Dezena(2) = "doze"
       Dezena(3) = "treze"
       Dezena(4) = "quatorze"
       Dezena(5) = "quinze"
       Dezena(6) = "dezesseis"
       Dezena(7) = "dezessete"
       Dezena(8) = "dezoito"
       Dezena(9) = "dezenove"
       Dezena(10) = "vinte"
       Dezena(11) = "trinta"
       Dezena(12) = "quarenta"
       Dezena(13) = "cinquenta"
       Dezena(14) = "sessenta"
       Dezena(15) = "setenta"
       Dezena(16) = "oitenta"
       Dezena(17) = "noventa"
       Centena(1) = "cento"
       Centena(2) = "duzentos"
       Centena(3) = "trezentos"
       Centena(4) = "quatrocentos"
       Centena(5) = "quinhentos"
       Centena(6) = "seiscentos"
       Centena(7) = "setecentos"
       Centena(8) = "oitocentos"
       Centena(9) = "novecentos"
       Inteiro = Int(numero)
       Tamanho = Len(Inteiro)
       
       Select Case Tamanho
              Case 1: F_ValueExtensive = F_Untiy(Inteiro)
              Case 2: F_ValueExtensive = F_Teden(Inteiro)
              Case 3: F_ValueExtensive = F_HundRed(Inteiro)
              Case 4
                   If Right(Inteiro, 3) = 0 Then
                      F_ValueExtensive = F_Untiy(Left(Inteiro, 1)) & " mil"
                   Else
                      If Int(Right(Inteiro, 3)) > 99 Then
                         F_ValueExtensive = F_Untiy(Left(Inteiro, 1)) & " mil e " & F_HundRed(Int(Right(Inteiro, 3)))
                      ElseIf Int(Right(Inteiro, 3)) > 9 And Int(Right(Inteiro, 3)) < 100 Then
                             F_ValueExtensive = F_Untiy(Left(Inteiro, 1)) & " mil e " & F_Teden(Int(Right(Inteiro, 3)))
                      ElseIf Int(Right(Inteiro, 3)) < 10 Then
                             F_ValueExtensive = F_Untiy(Left(Inteiro, 1)) & " mil e " & F_Untiy(Int(Right(Inteiro, 3)))
                      End If
                   End If
              Case 5
                   If Right(Inteiro, 3) = 0 Then
                      F_ValueExtensive = F_Teden(Left(Inteiro, 2)) & " mil "
                   Else
                      If Int(Right(Inteiro, 3)) > 99 Then
                         F_ValueExtensive = F_Teden(Left(Inteiro, 2)) & " mil e " & F_HundRed(Right(Inteiro, 3))
                      ElseIf Int(Right(Inteiro, 3)) > 9 And Int(Right(Inteiro, 3)) < 100 Then
                             F_ValueExtensive = F_Teden(Left(Inteiro, 2)) & " mil e " & F_Teden(Int(Right(Inteiro, 3)))
                      ElseIf Int(Right(Inteiro, 3)) < 10 Then
                             F_ValueExtensive = F_Teden(Left(Inteiro, 2)) & " mil e " & F_Untiy(Int(Right(Inteiro, 3)))
                      End If
                   End If
              Case 6
                   If Right(Inteiro, 3) = 0 Then
                      F_ValueExtensive = F_HundRed(Left(Inteiro, 3)) & " mil "
                   ElseIf Int(Right(Inteiro, 3)) > 99 Then
                          F_ValueExtensive = F_HundRed(Left(Inteiro, 3)) & " mil e " & F_HundRed(Int(Right(Inteiro, 3)))
                   ElseIf Int(Right(Inteiro, 3)) > 9 And Int(Right(Inteiro, 3)) < 100 Then
                          F_ValueExtensive = F_HundRed(Left(Inteiro, 3)) & " mil e " & F_Teden(Int(Right(Inteiro, 3)))
                   ElseIf Int(Right(Inteiro, 3)) < 10 Then
                          F_ValueExtensive = F_HundRed(Left(Inteiro, 3)) & " mil e " & F_Untiy(Int(Right(Inteiro, 3)))
                   End If
       End Select
       F_ValueExtensive = F_ValueExtensive & " reais"
       If numero - Int(numero) <> 0 Then
          Dim fra As String
          fra = Right(numero, 2)
          If InStr(1, fra, ",") <> 0 Then fra = Right(fra, 1) * 10
          If fra >= 10 Then
             F_ValueExtensive = F_ValueExtensive & " e " & F_Teden(fra) & " centavos"
          ElseIf fra < 10 Then
                 F_ValueExtensive = F_ValueExtensive & " e " & F_Untiy(fra) & " centavos"
          End If
       End If
End Function
Rem **************************************************************************************

Rem *** Função para transformar sifras em extenso ******
Public Function F_Untiy(numero As String) As String
       If numero > 0 Then F_Untiy = Unidade(numero)
End Function
Rem *************************************************************************************************************
Public Function F_Teden(numero As String) As String
       If numero > 9 And numero < 21 Then
          F_Teden = Dezena(numero - 10)
       ElseIf numero >= 21 And numero <= 99 Then
              If Right(numero, 1) = "0" Then
                 F_Teden = Dezena(Int(Left(numero, 1) + 8))
              Else
                 F_Teden = Dezena(Int(1 & Int(Left(numero, 1) - 2))) & " e " & Unidade(Int(Right(numero, 1)))
              End If
       End If
End Function
Rem ***************************************************************************************************************

Rem ****************************************************
Public Function F_HundRed(numero As String) As String
       If Mid(numero, 2, 2) = 0 Then
          If numero = 100 Then
             F_HundRed = "cem"
          Else
             F_HundRed = Centena(Left(numero, 1))
          End If
       ElseIf Mid(numero, 3, 1) = 0 Then
              F_HundRed = Centena(Left(numero, 1)) & " e " & F_Teden(Mid(numero, 2, 2))
       ElseIf Mid(numero, 2, 1) = 0 Then
              F_HundRed = Centena(Int(Left(numero, 1))) & " e " & Unidade(Int(Right(numero, 1)))
       Else
          F_HundRed = Centena(Int(Left(numero, 1))) & " e " & F_Teden(Int(Right(numero, 2)))
       End If
End Function
Rem ******************************************************
Rem *** EXCLUDE IN THE REGISTER ***
Public Function F_CancelRegister(argTable As String, argID As Integer, argFieldID As String) As Boolean
       On Error GoTo GoF_ExcludeRegister
         
       If Trim(argTable) = vbNullString Or argID = 0 Then GoTo GoF_ExcludeRegister
         
       CnnConexao.Execute "Update " & argTable & " Set " & argTable & ".FlagCancelado=True, " & _
                           argTable & ".LoginExclusao = '" & NomeUsuario & "', " & _
                           argTable & ".DataExclusao = '" & Date & "' ," & _
                           argTable & ".HoraExclusao = '" & time & "'" & _
                          " Where " & argTable & ".ID_" & argFieldID & "=" & argID, iRecordsAffected, adExecuteNoRecords
       F_CancelRegister = True
       Exit Function
                                                        
GoF_ExcludeRegister:
        F_CancelRegister = False
End Function

Rem *** FUNCTION PARA CONFIRMA SE O USUÁRIO TEM ACESSO ***
Public Function F_Password(argUser As Integer, argCode As String) As Boolean
       Dim SearchWho As Integer
       
       On Error GoTo errF_Password
       If argUser = 0 Or NomeUsuario = "HIBRIDUS" Then
          If NomeUsuario = "HIBRIDUS" Then
             F_Password = True
          Else
             F_Password = False
          End If
       Else
            Dim rstUser As New ADODB.Recordset
            Dim cmdUser As New ADODB.Command
            
'            Set cmdUser.ActiveConnection = CnnConexao
'                cmdUser.CommandText = "SP_AcessoGrupo"
'           ' Set rstUser = cmdUser.Execute(, argUser, adCmdStoredProc)
'            Set rstUser = cmdUser.Execute(, , adCmdStoredProc)
'            With rstUser
'                 If .RecordCount > 0 Then
'                    If !ID_Grupo > 0 Then
'                       SearchWho = !ID_Grupo
'                    Else
'                       SearchWho = argUser
'                    End If
'                 Else
'                    SearchWho = argUser
'                 End If
'                 .Close
'            End With
'            Set rstUser = Nothing
'            Set cmdUser = Nothing
            
            Dim rstPassword As New ADODB.Recordset
            Dim cmdPassword As New ADODB.Command
            
            Set cmdPassword.ActiveConnection = CnnConexao
                cmdPassword.CommandText = "SP_AcessosCodeAcesso"
            Set rstPassword = cmdPassword.Execute(, Array(argUser, argCode), adCmdStoredProc)
            With rstPassword
                 F_Password = .RecordCount > 0
                 .Close
            End With
            Set rstPassword = Nothing
            Set cmdPassword = Nothing
       End If
       Exit Function
       
errF_Password:
       'rstPassword.Close
       Set rstPassword = Nothing
       Set cmdPassword = Nothing
       F_Password = False
End Function

 Public Function ExecCmd(cmdline$)
      Dim proc As PROCESS_INFORMATION
      Dim start As STARTUPINFO
      Dim Ret&
      
      start.dwflags = STARTF_USESHOWWINDOW
      start.wShowWindow = SW_HIDE
      start.cb = Len(start)

      Ret& = CreateProcessA(vbNullString, cmdline$, 0&, 0&, 1&, NORMAL_PRIORITY_CLASS, 0&, vbNullString, start, proc)

      Ret& = WaitForSingleObject(proc.hProcess, INFINITE)
      Call GetExitCodeProcess(proc.hProcess, Ret&)
      Call CloseHandle(proc.hThread)
      Call CloseHandle(proc.hProcess)
      ExecCmd = Ret&
   End Function
Function AjustaNum(vVal As Double, vDec As Integer) As String
   Dim vMask As String
   'AjustaNum = LTrim(Str(Int(vVal)) & "." & RPad(Trim(Str(Int((vVal - Int(vVal)) * 10 ^ vDec))), vDec, "0"))
   Select Case vDec
        Case 0
            vMask = "##,##0"
        Case 1
            vMask = "##,##0.0"
        Case 2
            vMask = "##,##0.00"
        Case 3
            vMask = "##,##0.000"
        Case 4
            vMask = "##,##0.0000"
   End Select
  
   AjustaNum = Replace(Replace(Format(vVal, vMask), ".", ""), ",", ".")

End Function

Public Function F_VerificaParametro() As Boolean

  On Error Resume Next
            Dim rstVerificaParametro As New ADODB.Recordset
            
            Let SqlView = "Select * From Vendas_ConfiguracaoFaturamento"
            Set rstVerificaParametro = CreateObject("ADODB.Recordset")
            Set rstVerificaParametro.ActiveConnection = CnnConexao
                 rstVerificaParametro.Open SqlView, , adOpenForwardOnly, adLockReadOnly
            With rstVerificaParametro
                 F_VerificaParametro = rstVerificaParametro!FlagPedidoBalcao
                 .Close
            End With
            Set rstVerificaParametro = Nothing
End Function

Public Function F_TrocaLogo(ByVal sCaminho As String) As Boolean
       Dim fso As New FileSystemObject
       
On Error GoTo ErrorLoadPicture
       If sCaminho = vbNullString Then GoTo errSaiNaoExiste
      
       'If Not FSO.FolderExists(sCaminho) Then GoTo errSaiNaoExiste
       HBSLoc.picOriginal = Nothing
       HBSLoc.picOriginal = LoadPicture(sCaminho)
       F_TrocaLogo = True
       Exit Function
         
ErrorLoadPicture:
           S_ErroBox "Erro ao carregar Logo da empresa..", _
                     "Verifique o caminho e o nome da imagem.", _
                     "Logo da Empresa."
            Exit Function
            
errSaiNaoExiste:
                F_TrocaLogo = False
End Function

Public Function SendKeysA(ByVal vKey As Integer, Optional booDown As Boolean = False)

   Dim GInput(0) As GENERALINPUT

   Dim KInput As KEYBDINPUT

   KInput.wVk = vKey

   If Not booDown Then

       KInput.dwflags = KEYEVENTF_KEYUP

   End If

   GInput(0).dwType = INPUT_KEYBOARD

   CopyMemory GInput(0).xi(0), KInput, Len(KInput)

   Call SendInput(1, GInput(0), Len(GInput(0)))

End Function


'Public Function F_TrocaLogo(ByVal sCaminho As String, ByVal sImagem As String) As Boolean
'       Dim FSO As New FileSystemObject
'
'On Error GoTo ErrorLoadPicture
'
'       If sCaminho = vbNullString Then GoTo errSaiNaoExiste
'       If sImagem = vbNullString Then GoTo errSaiNaoExiste
'       If Not FSO.FolderExists(sCaminho) Then GoTo errSaiNaoExiste
'       If Not FSO.FileExists(sCaminho + "\" + sImagem) Then GoTo errSaiNaoExiste
'
'       HBSLoc.picOriginal = Nothing
'       HBSLoc.picOriginal = LoadPicture(sCaminho + "\" + sImagem)
'       F_TrocaLogo = True
'       Exit Function
'
'ErrorLoadPicture:
'           S_ErroBox "Erro ao carregar Logo da empresa..", _
'                     "Verifique o caminho e o nome da imagem.", _
'                     "Logo da Empresa."
'            Exit Function
'
'errSaiNaoExiste:
'                F_TrocaLogo = False
'End Function
'

Public Function LiberaEquipamentos()
On Error GoTo ErrorLiberaEquipamentos
       Dim sqlContratoEncerrado As String
       Dim rstContratoEncerrado As New ADODB.Recordset
       
       Let sqlContratoEncerrado = "SELECT Vendas_CadastroProdutosPatrimonio.ID_Patrimonio, Vendas_CadastroProdutosPatrimonio.Patrimonio, Vendas_CadastroProdutosPatrimonio.ID_Pedido, Vendas_Orcamentos.Situacao" & _
                                 " FROM Vendas_CadastroProdutosPatrimonio LEFT JOIN Vendas_Orcamentos ON Vendas_CadastroProdutosPatrimonio.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                 " WHERE Vendas_Orcamentos.Situacao = 'ENCERRADO' AND Vendas_CadastroProdutosPatrimonio.FlagExclusao=False"
                                 
      Set rstContratoEncerrado = CreateObject("ADODB.RecordSet")
      Set rstContratoEncerrado.ActiveConnection = CnnConexao
          rstContratoEncerrado.Open sqlContratoEncerrado, , adOpenKeyset, adCmdTable
      With rstContratoEncerrado
          If .RecordCount > 0 Then .MoveFirst
          Do While Not .EOF
                 CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set " & _
                                    " ID_Cliente = 0 " & _
                                    ",ID_Pedido = 0  " & _
                                    ",ID_Obra = 0  " & _
                                    ",Contrato = Null  " & _
                                    " Where Vendas_CadastroProdutosPatrimonio.ID_Patrimonio = " & !ID_Patrimonio
                 .MoveNext
           Loop
      End With
      Exit Function
      
ErrorLiberaEquipamentos:
     S_ErroBox "Erro na função que libera equipamentos!", _
               "Avise o suporte sobre o ocorrido", _
               "Liberação de Equipamentos"
End Function
Rem *** RETORNA O MES POR EXTENSO **********************************************
Public Function F_ExtractsMonth(argData As Date) As String
       F_ExtractsMonth = Choose(Month(argData), "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro")
End Function


Public Function F_Cep(XCep As String)
    On Error GoTo errorCEP
    
    Dim xlink As String
    Set myXML = New DOMDocument60
    myXML.resolveExternals = True
    myXML.validateOnParse = True
    myXML.async = False
    xlink = "http://cep.republicavirtual.com.br/web_cep.php?cep=" & XCep & "&formato=xml"
    myXML.Load (xlink)
       
    For Each X In myXML.documentElement.childNodes
        Select Case X.nodeName
               Dim xRua As String
               Dim xtipo As String
               Case Is = "logradouro"
                    CEP_Rua = UCase$(X.childNodes(0).Text)
               Case Is = "uf"
                    CEP_Estado = UCase$(X.childNodes(0).Text)
               Case Is = "cidade"
                    CEP_Cidade = UCase$(X.childNodes(0).Text)
               Case Is = "bairro"
                    CEP_Bairro = UCase$(X.childNodes(0).Text)
               Case Is = "tipo_logradouro"
                    xtipo = UCase$(X.childNodes(0).Text)
               Case Is = "resultado"
                    CEP_Retorno = UCase$(X.childNodes(0).Text)
                    
        End Select
        CEP_Logradouro = xtipo & " " & CEP_Rua
    Next
    Exit Function
    
errorCEP:
    CEP_Retorno = "0"
End Function
Public Function F_CNPJ(XCNPJ As String)
    On Error GoTo errorCEP
'    Dim xlink As String
'    Set myXML = New DOMDocument
'    myXML.resolveExternals = True
'    myXML.validateOnParse = True
'    myXML.async = False
'    xlink = "http://receitaws.com.br/v1/cnpj/" & XCNPJ & "formato=xml"
'    myXML.Load (xlink)
errorCEP:
    CEP_Retorno = "0"
End Function

Public Function F_TotalCadastrados(argCliente As Boolean) As Long
       On Error GoTo GoF_ClientesCadastrados
       
       Dim rstTotalCadastrados As New ADODB.Recordset
       Dim sqlTotalCadastrados As String
       If argCliente Then
           Let sqlTotalCadastrados = "Select count(ID_Cliente) as Total From Cadastro_Clientes Where FlagExclusao = False"
       Else
           Let sqlTotalCadastrados = "Select count(ID_Fornecedor) as Total From Cadastro_Fornecedor Where FlagExclusao = False"
       End If
                                                 
       Set rstTotalCadastrados = CreateObject("ADODB.Recordset")
       Set rstTotalCadastrados.ActiveConnection = CnnConexao
           rstTotalCadastrados.Open sqlTotalCadastrados, , adOpenForwardOnly, adLockReadOnly
       With rstTotalCadastrados
            If .RecordCount > 0 Then
               .MoveLast: .MoveFirst
               F_TotalCadastrados = !Total
            Else
               F_TotalCadastrados = 0
            End If
            .Close
            Set rstTotalCadastrados = Nothing
       End With
       Exit Function
       
GoF_ClientesCadastrados:
        F_TotalCadastrados = 0
End Function

Public Function fVerificaCriaPasta(caminho As String) As Boolean
       Dim vetorPasta As Variant
       Dim conta As Integer
       Dim caminhoCompleto As String
       
On Error GoTo errVerificaCriaPasta

       If caminho = vbNullString Then fVerificaCriaPasta = True
       If fso.FolderExists(caminho) Then fVerificaCriaPasta = True
        
       vetorPasta = Split(caminho, "\")
       For conta = LBound(vetorPasta) To UBound(vetorPasta)
           If InStr(vetorPasta(conta), ":") > 0 Then
              caminhoCompleto = caminhoCompleto + vetorPasta(conta)
           Else
              caminhoCompleto = caminhoCompleto + "\" + vetorPasta(conta)
              If Not fso.FolderExists(caminhoCompleto) Then
                 fso.CreateFolder caminhoCompleto
              End If
           End If
      Next
      fVerificaCriaPasta = True
      Exit Function
       
errVerificaCriaPasta:
        'sRegistraLogErros Err.Number, Err.Description, "BasFunction -> fVerificaCriaPasta"
        fVerificaCriaPasta = False
End Function

Public Function FExportarRegistrosMobile(argCliente As Long, Tabela As String) As Boolean
    Dim Exportar, resposta, response As String
    Dim contentType, url As String
    Dim Obj As MSXML2.XMLHTTP60
    Dim rstExportar As New ADODB.Recordset
    Dim cmdExportar As New ADODB.Command
    
    Select Case Tabela
           Case "Cliente"
                Exportar = vbNullString
                Set cmdExportar.ActiveConnection = CnnConexao
                    cmdExportar.CommandText = "SP_ReturnBoletosCliente"
                Set rstExportar = cmdExportar.Execute(, argCliente, adCmdStoredProc)
                With rstExportar
                     If .RecordCount > 0 Then
                        Exportar = Exportar & EmpresaID & ";"
                        Exportar = Exportar & !ID_Cliente & ";"
                        Exportar = Exportar & !CNPJ & ";"
                        Exportar = Exportar & !InscricaoEstadual & ";"
                        Exportar = Exportar & !Nome & ";"
                        Exportar = Exportar & !Fantasia & ";"
                        Exportar = Exportar & !cep & ";"
                        Exportar = Exportar & !Endereco & ";"
                        Exportar = Exportar & !numero & ";"
                        Exportar = Exportar & !Complemento & ";"
                        Exportar = Exportar & !Bairro & ";"
                        Exportar = Exportar & !Cidade & ";"
                        Exportar = Exportar & !Estado & ";"
                        Exportar = Exportar & !Telefone & ";"
                        Exportar = Exportar & !Celular & ";"
                        Exportar = Exportar & !email & ";"
                        Exportar = Exportar & !Site & ";"
                        Exportar = Exportar & !Contato
                     End If
                End With
                rstExportar.Close
                url = UrlMobile & "table=tab_clientes&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&cliente[]="
                S_RegistraLogErros 0, "Exportando Cliente", resposta
                
             Case "Obra"
                Set cmdExportar.ActiveConnection = CnnConexao
                    cmdExportar.CommandText = "SP_ReturnObra"
                Set rstExportar = cmdExportar.Execute(, argCliente, adCmdStoredProc)
                With rstExportar
                     If .RecordCount > 0 Then
                         Exportar = Exportar & EmpresaID & ";"
                         Exportar = Exportar & !ID_Obras & ";"
                         Exportar = Exportar & !ID_Cliente & ";"
                         Exportar = Exportar & !CEI & ";"
                         Exportar = Exportar & !Nome & ";"
                         Exportar = Exportar & !Fantasia & ";"
                         Exportar = Exportar & !Endereco & ";"
                         Exportar = Exportar & !numero & ";"
                         Exportar = Exportar & !Complemento & ";"
                         Exportar = Exportar & !Bairro & ";"
                         Exportar = Exportar & !Cidade & ";"
                         Exportar = Exportar & !Estado & ";"
                         Exportar = Exportar & !cep & ";"
                         Exportar = Exportar & !Telefone & ";"
                         Exportar = Exportar & !Celular & ";"
                         Exportar = Exportar & !Contato & ";"
                         Exportar = Exportar & !email
                     End If
                End With
                rstExportar.Close
                url = UrlMobile & "table=tab_obras&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&obra[]="
           Case "ReceitasXDespesasHeader"
                Exportar = Exportar & EmpresaID & ";"
                Exportar = Exportar & 1 & ";"
                Exportar = Exportar & "RECEITAS X DESPESAS ; COMPARATIVO MENSAL;RECEITAS ; DESPESAS"
                url = UrlMobile & "table=tab_gr_line&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&gr_line_header[]="
           Case "ReceitasXDespesas"
                Set cmdExportar.ActiveConnection = CnnConexao
                    cmdExportar.CommandText = "SP_ReturnReceitasXDespesas"
                Set rstExportar = cmdExportar.Execute(, Array("01/01/" & Right(Date, 4), "31/12/" & Right(Date, 4)), adCmdStoredProc)
                With rstExportar
                     If .RecordCount > 0 Then
                        Do While Not .EOF
                                If !Mes = 1 Then Exportar = Exportar & "1;1; Jan;" & AjustaNum(!TotalMesReceitas, 2) & ";" & AjustaNum(!TotalMesDespesas, 2)
                                If !Mes = 2 Then Exportar = Exportar & "2;1; Fev;" & AjustaNum(!TotalMesReceitas, 2) & ";" & AjustaNum(!TotalMesDespesas, 2)
                                If !Mes = 3 Then Exportar = Exportar & "3;1; Mar;" & AjustaNum(!TotalMesReceitas, 2) & ";" & AjustaNum(!TotalMesDespesas, 2)
                                If !Mes = 4 Then Exportar = Exportar & "4;1; Abr;" & AjustaNum(!TotalMesReceitas, 2) & ";" & AjustaNum(!TotalMesDespesas, 2)
                                If !Mes = 5 Then Exportar = Exportar & "5;1; Mai;" & AjustaNum(!TotalMesReceitas, 2) & ";" & AjustaNum(!TotalMesDespesas, 2)
                                If !Mes = 6 Then Exportar = Exportar & "6;1; Jun;" & AjustaNum(!TotalMesReceitas, 2) & ";" & AjustaNum(!TotalMesDespesas, 2)
                                If !Mes = 7 Then Exportar = Exportar & "7;1; Jul;" & AjustaNum(!TotalMesReceitas, 2) & ";" & AjustaNum(!TotalMesDespesas, 2)
                                If !Mes = 8 Then Exportar = Exportar & "8;1; Ago;" & AjustaNum(!TotalMesReceitas, 2) & ";" & AjustaNum(!TotalMesDespesas, 2)
                                If !Mes = 9 Then Exportar = Exportar & "9;1; Set;" & AjustaNum(!TotalMesReceitas, 2) & ";" & AjustaNum(!TotalMesDespesas, 2)
                                If !Mes = 10 Then Exportar = Exportar & "10;1; Out;" & AjustaNum(!TotalMesReceitas, 2) & ";" & AjustaNum(!TotalMesDespesas, 2)
                                If !Mes = 11 Then Exportar = Exportar & Exportar & "11;1; Nov;" & AjustaNum(!TotalMesReceitas, 2) & ";" & AjustaNum(!TotalMesDespesas, 2)
                                If !Mes = 12 Then Exportar = Exportar & "12;1; Dez;" & AjustaNum(!TotalMesReceitas, 2) & ";" & AjustaNum(!TotalMesDespesas, 2)
                                .MoveNext
                                If Not .EOF Then Exportar = Exportar & "&gr_line_itens[]="
                        Loop
                     End If
                    
                End With
                url = UrlMobile & "table=tab_gr_line_itens&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&gr_line_itens[]="
           
           
           
           Case "Header-GraficoCurvaABC"
                
                Exportar = Exportar & EmpresaID & ";"
                Exportar = Exportar & 1 & ";"
                Exportar = Exportar & "CURVA ABC " & ";"
                Exportar = Exportar & "CLIENTES - " & F_ExtractsMonth(Date) & "/" & Right(Date, 4)
                url = UrlMobile & "table=tab_gr_donut&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&gr_donut_header[]="
                
           Case "GraficoCurvaABC"
                Set cmdExportar.ActiveConnection = CnnConexao
                    cmdExportar.CommandText = "SP_ReturnCurvaABCClientesOrcamentos"
                Set rstExportar = cmdExportar.Execute(, Array("01/" & Right(Date, 7), CStr(Date)), adCmdStoredProc)
                With rstExportar
                     Dim Contador As Integer
                     If .RecordCount > 0 Then
                        Do While Not .EOF
                                Exportar = Exportar & EmpresaID & ";"
                                Exportar = Exportar & EmpresaID & ";"
                                Exportar = Exportar & Left(!Cliente, 12) & ";"
                                Exportar = Exportar & AjustaNum(!Total, 0)
                                .MoveNext
                                Contador = Contador + 1
                                If Contador > 6 Then Exit Do
                                Exportar = Exportar & "&gr_donut_itens[]="
                        Loop
                     End If
                End With
                rstExportar.Close
                url = UrlMobile & "table=tab_gr_donut_itens&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&gr_donut_itens[]="
                
           Case "TotaisDiarios"
         
                    Dim cnnPainelEmpresario As New ADODB.Connection
                    Dim rstPainelEmpresario As New ADODB.Recordset
                    Dim cmdPainelEmpresario As New ADODB.Command
                    Dim TotalLocacao As Double
                    Dim TotalRenovacao As Double
                    Dim TotalManutencao As Double
                    Dim TotalFuros As Double
                    Dim TotalDeVendas As Double
                    Dim EquipamentosLocados As Double
                    Dim EquipamentosReLocados As Double
                    Dim ContasaPagar As Double
                    Dim ContasaReceber As Double
                    Dim TicketMedio  As Double
        
                    Set cmdPainelEmpresario.ActiveConnection = CnnConexao
                        cmdPainelEmpresario.CommandText = "SP_Return_PE_TotalDeOrcamentos"
                    Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(Date), adCmdStoredProc)
                    With rstPainelEmpresario
                         If .RecordCount > 0 Then
                                 If Not IsNull(!TotalDeOrcamentos) Then TotalLocacao = !TotalDeOrcamentos
                         End If
                         .Close
                    End With
                    
                           
                    Set cmdPainelEmpresario.ActiveConnection = CnnConexao
                        cmdPainelEmpresario.CommandText = "SP_Return_PE_TotalDeOrcamentosRenovacao"
                    Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(Date), adCmdStoredProc)
                    With rstPainelEmpresario
                         If .RecordCount > 0 Then
                                 If Not IsNull(!TotalDeRenovacao) Then TotalRenovacao = !TotalDeRenovacao
                         End If
                         .Close
                    End With
                    
                    Set cmdPainelEmpresario.ActiveConnection = CnnConexao
                        cmdPainelEmpresario.CommandText = "SP_Return_PE_TotalDeOrcamentosManutencao"
                    Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(Date), adCmdStoredProc)
                    With rstPainelEmpresario
                         If .RecordCount > 0 Then
                                 If Not IsNull(!TotalOrcamentosManutencao) Then TotalManutencao = !TotalOrcamentosManutencao
                         End If
                         .Close
                    End With
                    
                    Set cmdPainelEmpresario.ActiveConnection = CnnConexao
                        cmdPainelEmpresario.CommandText = "SP_Return_PE_TotalDeOrcamentosFuros"
                    Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(Date), adCmdStoredProc)
                    With rstPainelEmpresario
                         If .RecordCount > 0 Then
                                 If Not IsNull(!TotalFuros) Then TotalFuros = !TotalFuros
                         End If
                         .Close
                    End With
                    
                    Set cmdPainelEmpresario.ActiveConnection = CnnConexao
                        cmdPainelEmpresario.CommandText = "SP_Return_PE_TotalEquipamentosLocados"
                    Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(Date), adCmdStoredProc)
                    With rstPainelEmpresario
                         If .RecordCount > 0 Then
                                 If Not IsNull(!EquipamentosLocados) Then EquipamentosLocados = !EquipamentosLocados
                         End If
                         .Close
                    End With
                    
                    Set cmdPainelEmpresario.ActiveConnection = CnnConexao
                        cmdPainelEmpresario.CommandText = "SP_Return_PE_TotalEquipamentosReLocados"
                    Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(Date), adCmdStoredProc)
                    With rstPainelEmpresario
                         If .RecordCount > 0 Then
                                 If Not IsNull(!EquipamentosReLocados) Then EquipamentosReLocados = !EquipamentosReLocados
                         End If
                         .Close
                    End With
                    
                    Set cmdPainelEmpresario.ActiveConnection = CnnConexao
                        cmdPainelEmpresario.CommandText = "SP_Return_PE_ContasaPagar"
                    Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(Date), adCmdStoredProc)
                    With rstPainelEmpresario
                         If .RecordCount > 0 Then
                                ContasaPagar = "0,00"
                                If Not IsNull(!ContasaPagar) Then ContasaPagar = !ContasaPagar
                         End If
                         .Close
                    End With
                      
                    Set cmdPainelEmpresario.ActiveConnection = CnnConexao
                        cmdPainelEmpresario.CommandText = "SP_Return_PE_ContasaReceber"
                    Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(Date), adCmdStoredProc)
                    With rstPainelEmpresario
                         If .RecordCount > 0 Then
                                If Not IsNull(!ContasaReceber) Then ContasaReceber = !ContasaReceber
                         Else
                                ContasaReceber = "0,00"
                         End If
                         .Close
                    End With
                    TotalDeVendas = Format(CDbl(TotalLocacao) + CDbl(TotalRenovacao) + CDbl(TotalManutencao) + CDbl(TotalFuros), cMaskCurrency)
                    If TotalDeVendas > 0 And (EquipamentosLocados > 0 Or EquipamentosReLocados > 0) Then
                         TicketMedio = CDbl(TotalDeVendas) / (CDbl(EquipamentosLocados) + CDbl(EquipamentosReLocados))
                    End If
                    Set rstPainelEmpresario = Nothing
                    Set cmdPainelEmpresario = Nothing
                    Exportar = UrlMobile & "table=banner&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=" & _
                           "&banner_valores[]= 1;" & EmpresaID & "; Locações;R$ " & Format(TotalLocacao, cMaskCurrency) & "; " & Date & "; " & _
                           "&banner_valores[]= 2;" & EmpresaID & "; Renovações;R$ " & Format(TotalRenovacao, cMaskCurrency) & "; " & Date & ";" & _
                           "&banner_valores[]= 3;" & EmpresaID & "; Manutenções;R$ " & Format(TotalManutencao, cMaskCurrency) & "; " & Date & ";" & _
                           "&banner_valores[]= 4;" & EmpresaID & "; Furos;R$ " & Format(TotalFuros, cMaskCurrency) & "; " & Date & ";" & _
                           "&banner_valores[]= 5;" & EmpresaID & "; Total Geral;R$ " & Format(TotalDeVendas, cMaskCurrency) & "; " & Date & ";" & _
                           "&banner_valores[]= 6;" & EmpresaID & "; Equip. Locados;" & EquipamentosLocados & "; " & Date & ";" & _
                           "&banner_valores[]= 7;" & EmpresaID & "; Equip. Realocados;" & EquipamentosReLocados & "; " & Date & ";" & _
                           "&banner_valores[]= 8;" & EmpresaID & "; Contas a Pagar;R$ " & Format(ContasaPagar, cMaskCurrency) & "; " & Date & ";" & _
                           "&banner_valores[]= 9;" & EmpresaID & "; Contas a Receber;R$ " & Format(ContasaReceber, cMaskCurrency) & "; " & Date & ";" & _
                           "&banner_valores[]= 10;" & EmpresaID & "; Ticket Médio;R$ " & Format(TicketMedio, cMaskCurrency) & "; " & Date
                  Case "VendasMensaisHeader"
'                            Exportar = "https://hibridusmobile.webduton.com.br/ws/cliente.php?table=tab_gr_bar&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=" & _
'                                        "&gr_bar_header[]=1;" & EmpresaID & "; VENDAS MENSAIS ;JAN-" & Right(Date, 4) & " DEZ-" & Right(Date, 4) & ";VENDAS " & Right(Date, 4) & ";VENDAS " & Right(Date - 360, 4)

                             Exportar = UrlMobile & "table=tab_gr_bar&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=" & _
                                        "&gr_bar_header[]=1;1; VENDAS MENSAIS ; COMPARATIVO DE VENDAS ;ANO ANTERIOR ; ANO ATUAL"

                   Case "VendasMensais"
                            SCarregaVendasMes
                            Exportar = UrlMobile & "table=tab_gr_bar_itens&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=" & _
                                        "&gr_bar_itens[]=1;" & EmpresaID & "; Jan; " & AjustaNum(JaneiroAnterior, 2) & "; " & AjustaNum(JaneiroAtual, 2) & _
                                        "&gr_bar_itens[]=2;" & EmpresaID & "; Fev; " & AjustaNum(FevereiroAnterior, 2) & "; " & AjustaNum(FevereiroAtual, 2) & _
                                        "&gr_bar_itens[]=3;" & EmpresaID & "; Mar; " & AjustaNum(MarcoAnterior, 2) & "; " & AjustaNum(MarcoAtual, 2) & _
                                        "&gr_bar_itens[]=4;" & EmpresaID & "; Abr; " & AjustaNum(AbrilAnterior, 2) & "; " & AjustaNum(AbrilAtual, 2) & _
                                        "&gr_bar_itens[]=5;" & EmpresaID & "; Mai; " & AjustaNum(MaioAnterior, 2) & "; " & AjustaNum(MaioAtual, 2) & _
                                        "&gr_bar_itens[]=6;" & EmpresaID & "; Jun; " & AjustaNum(JunhoAnterior, 2) & "; " & AjustaNum(JunhoAtual, 2) & _
                                        "&gr_bar_itens[]=7;" & EmpresaID & "; Jul; " & AjustaNum(JulhoAnterior, 2) & "; " & Format(JulhoAtual, cMaskCurrency) & _
                                        "&gr_bar_itens[]=8;" & EmpresaID & "; Ago; " & AjustaNum(AgostoAnterior, 2) & "; " & AjustaNum(AgostoAtual, 2) & _
                                        "&gr_bar_itens[]=9;" & EmpresaID & "; Set; " & AjustaNum(SetembroAnterior, 2) & "; " & AjustaNum(Setembroatual, 2) & _
                                        "&gr_bar_itens[]=10;" & EmpresaID & "; Out; " & AjustaNum(OutubroAnterior, 2) & "; " & AjustaNum(OutubroAtual, 2) & _
                                        "&gr_bar_itens[]=11;" & EmpresaID & "; Nov; " & AjustaNum(NovembroAnterior, 2) & "; " & AjustaNum(NovembroAtual, 2) & _
                                        "&gr_bar_itens[]=12;" & EmpresaID & "; Dez; " & AjustaNum(DezembroAnterior, 2) & "; " & AjustaNum(DezembroAtual, 2)
                                        

'
         End Select
         If Exportar = "" Then Exit Function
         url = url & Exportar
         contentType = "text/plain;charset=utf-8"
         Set Obj = New MSXML2.XMLHTTP60
         Obj.Open "GET", url
         Obj.setRequestHeader "Content-Type", contentType
         Obj.send
         
         resposta = Obj.responseText
         'MsgBox resposta
         FExportarRegistrosMobile = True
         
         Exit Function
        
         
Erro:
            MsgBox Err.Description
            FExportarRegistrosMobile = False

End Function

Private Sub SCarregaVendasMes()
        Dim cnnVendasMes As New ADODB.Connection
        Dim rstVendasMes As New ADODB.Recordset
        Dim cmdVendasMes As New ADODB.Command
        Dim rstDespesasMes As New ADODB.Recordset
        Dim cmdDespesasMes  As New ADODB.Command
        Dim IncluirGrafico As String
        
        JaneiroAtual = "0,00"
        FevereiroAtual = "0,00"
        MarcoAtual = "0,00"
        AbrilAtual = "0,00"
        MaioAtual = "0,00"
        JunhoAtual = "0,00"
        JulhoAtual = "0,00"
        AgostoAtual = "0,00"
        Setembroatual = "0,00"
        OutubroAtual = "0,00"
        NovembroAtual = "0,00"
        DezembroAtual = "0,00"
        
        DespesasJaneiro = "0,00"
        DespesasFevereiro = "0,00"
        DespesasMarco = "0,00"
        DespesasAbril = "0,00"
        DespesasMaio = "0,00"
        DespesasJunho = "0,00"
        DespesasJulho = "0,00"
        DespesasAgosto = "0,00"
        DespesasSetembro = "0,00"
        DespesasOutubro = "0,00"
        DespesasNovembro = "0,00"
        DespesasDezembro = "0,00"
        'Orçamentos
        Set cmdVendasMes.ActiveConnection = CnnConexao
            cmdVendasMes.CommandText = "SP_Return_PE_VendasPorMes"
        Set rstVendasMes = cmdVendasMes.Execute(, Array("01/01/" & Right(Date, 4), "31/12/" & Right(Date, 4)), adCmdStoredProc)
        With rstVendasMes
             If .RecordCount > 0 Then
                Do While Not .EOF
                        If !Mes = 1 Then JaneiroAtual = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 2 Then FevereiroAtual = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 3 Then MarcoAtual = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 4 Then AbrilAtual = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 5 Then MaioAtual = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 6 Then JunhoAtual = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 7 Then JulhoAtual = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 8 Then AgostoAtual = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 9 Then Setembroatual = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 10 Then OutubroAtual = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 11 Then NovembroAtual = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 12 Then DezembroAtual = Format(!TotalMesOrcamentos, cMaskCurrency)
                         .MoveNext
                Loop
             End If
        End With
        
        'Manutenção
        Set cmdVendasMes.ActiveConnection = CnnConexao
            cmdVendasMes.CommandText = "SP_Return_PE_ManutencaoPorMes"
        Set rstVendasMes = cmdVendasMes.Execute(, Array("01/01/" & Right(Date, 4), "31/12/" & Right(Date, 4)), adCmdStoredProc)
        With rstVendasMes
             If .RecordCount > 0 Then
                Do While Not .EOF
                        If !Mes = 1 Then JaneiroAtual = CDbl(JaneiroAtual) + !TotalMesManutencao
                        If !Mes = 2 Then FevereiroAtual = CDbl(FevereiroAtual) + !TotalMesManutencao
                        If !Mes = 3 Then MarcoAtual = CDbl(MarcoAtual) + !TotalMesManutencao
                        If !Mes = 4 Then AbrilAtual = CDbl(AbrilAtual) + !TotalMesManutencao
                        If !Mes = 5 Then MaioAtual = CDbl(MaioAtual) + !TotalMesManutencao
                        If !Mes = 6 Then JunhoAtual = CDbl(JunhoAtual) + !TotalMesManutencao
                        If !Mes = 7 Then JulhoAtual = CDbl(JulhoAtual) + !TotalMesManutencao
                        If !Mes = 8 Then AgostoAtual = CDbl(AgostoAtual) + !TotalMesManutencao
                        If !Mes = 9 Then Setembroatual = CDbl(Setembroatual) + !TotalMesManutencao
                        If !Mes = 10 Then OutubroAtual = CDbl(OutubroAtual) + !TotalMesManutencao
                        If !Mes = 11 Then NovembroAtual = CDbl(NovembroAtual) + !TotalMesManutencao
                        If !Mes = 12 Then DezembroAtual = CDbl(DezembroAtual) + !TotalMesManutencao
                         .MoveNext
                Loop
             End If
        End With
        
        
         'Furos
        Set cmdVendasMes.ActiveConnection = CnnConexao
            cmdVendasMes.CommandText = "SP_Return_PE_FurosPorMes"
        Set rstVendasMes = cmdVendasMes.Execute(, Array("01/01/" & Right(Date, 4), "31/12/" & Right(Date, 4)), adCmdStoredProc)
        With rstVendasMes
             If .RecordCount > 0 Then
                Do While Not .EOF
                        If !Mes = 1 Then JaneiroAtual = CDbl(JaneiroAtual) + !TotalMesFuros
                        If !Mes = 2 Then FevereiroAtual = CDbl(FevereiroAtual) + !TotalMesFuros
                        If !Mes = 3 Then MarcoAtual = CDbl(MarcoAtual) + !TotalMesFuros
                        If !Mes = 4 Then AbrilAtual = CDbl(AbrilAtual) + !TotalMesFuros
                        If !Mes = 5 Then MaioAtual = CDbl(MaioAtual) + !TotalMesFuros
                        If !Mes = 6 Then JunhoAtual = CDbl(JunhoAtual) + !TotalMesFuros
                        If !Mes = 7 Then JulhoAtual = CDbl(JulhoAtual) + !TotalMesFuros
                        If !Mes = 8 Then AgostoAtual = CDbl(AgostoAtual) + !TotalMesFuros
                        If !Mes = 9 Then Setembroatual = CDbl(Setembroatual) + !TotalMesFuros
                        If !Mes = 10 Then OutubroAtual = CDbl(OutubroAtual) + !TotalMesFuros
                        If !Mes = 11 Then NovembroAtual = CDbl(NovembroAtual) + !TotalMesFuros
                        If !Mes = 12 Then DezembroAtual = CDbl(DezembroAtual) + !TotalMesFuros
                         .MoveNext
                Loop
             End If
             
        End With
        
        JaneiroAnterior = "0,00"
        FevereiroAnterior = "0,00"
        MarcoAnterior = "0,00"
        AbrilAnterior = "0,00"
        MaioAnterior = "0,00"
        JunhoAnterior = "0,00"
        JulhoAnterior = "0,00"
        AgostoAnterior = "0,00"
        SetembroAnterior = "0,00"
        OutubroAnterior = "0,00"
        NovembroAnterior = "0,00"
        DezembroAnterior = "0,00"
        
        'Vendas do Ano Anterior
        Set cmdVendasMes.ActiveConnection = CnnConexao
            cmdVendasMes.CommandText = "SP_Return_PE_VendasPorMes"
        Set rstVendasMes = cmdVendasMes.Execute(, Array("01/01/" & Right(Date - 360, 4), "31/12/" & Right(Date - 360, 4)), adCmdStoredProc)
        With rstVendasMes
             If .RecordCount > 0 Then
                .MoveFirst
                Do While Not .EOF
                        If !Mes = 1 Then JaneiroAnterior = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 2 Then FevereiroAnterior = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 3 Then MarcoAnterior = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 4 Then AbrilAnterior = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 5 Then MaioAnterior = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 6 Then JunhoAnterior = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 7 Then JulhoAnterior = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 8 Then AgostoAnterior = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 9 Then SetembroAnterior = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 10 Then OutubroAnterior = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 11 Then NovembroAnterior = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 12 Then DezembroAnterior = Format(!TotalMesOrcamentos, cMaskCurrency)
                         .MoveNext
                Loop
              End If
        End With
        
        
           'Manutenção
        Set cmdVendasMes.ActiveConnection = CnnConexao
            cmdVendasMes.CommandText = "SP_Return_PE_ManutencaoPorMes"
        Set rstVendasMes = cmdVendasMes.Execute(, Array("01/01/" & Right(Date - 360, 4), "31/12/" & Right(Date - 360, 4)), adCmdStoredProc)
        With rstVendasMes
             If .RecordCount > 0 Then
                Do While Not .EOF
                        If !Mes = 1 Then JaneiroAnterior = CDbl(JaneiroAnterior) + !TotalMesManutencao
                        If !Mes = 2 Then FevereiroAnterior = CDbl(FevereiroAnterior) + !TotalMesManutencao
                        If !Mes = 3 Then MarcoAnterior = CDbl(MarcoAnterior) + !TotalMesManutencao
                        If !Mes = 4 Then AbrilAnterior = CDbl(AbrilAnterior) + !TotalMesManutencao
                        If !Mes = 5 Then MaioAnterior = CDbl(MaioAnterior) + !TotalMesManutencao
                        If !Mes = 6 Then JunhoAnterior = CDbl(JunhoAnterior) + !TotalMesManutencao
                        If !Mes = 7 Then JulhoAnterior = CDbl(JulhoAnterior) + !TotalMesManutencao
                        If !Mes = 8 Then AgostoAnterior = CDbl(AgostoAnterior) + !TotalMesManutencao
                        If !Mes = 9 Then SetembroAnterior = CDbl(SetembroAnterior) + !TotalMesManutencao
                        If !Mes = 10 Then OutubroAnterior = CDbl(OutubroAnterior) + !TotalMesManutencao
                        If !Mes = 11 Then NovembroAnterior = CDbl(NovembroAnterior) + !TotalMesManutencao
                        If !Mes = 12 Then DezembroAnterior = CDbl(DezembroAnterior) + !TotalMesManutencao
                         .MoveNext
                Loop
             End If
             
        End With
         'Furos
        Set cmdVendasMes.ActiveConnection = CnnConexao
            cmdVendasMes.CommandText = "SP_Return_PE_FurosPorMes"
        Set rstVendasMes = cmdVendasMes.Execute(, Array("01/01/" & Right(Date - 360, 4), "31/12/" & Right(Date - 360, 4)), adCmdStoredProc)
        With rstVendasMes
             If .RecordCount > 0 Then
                Do While Not .EOF
                        If !Mes = 1 Then JaneiroAnterior = CDbl(JaneiroAnterior) + !TotalMesFuros
                        If !Mes = 2 Then FevereiroAnterior = CDbl(FevereiroAnterior) + !TotalMesFuros
                        If !Mes = 3 Then MarcoAnterior = CDbl(MarcoAnterior) + !TotalMesFuros
                        If !Mes = 4 Then AbrilAnterior = CDbl(AbrilAnterior) + !TotalMesFuros
                        If !Mes = 5 Then MaioAnterior = CDbl(MaioAnterior) + !TotalMesFuros
                        If !Mes = 6 Then JunhoAnterior = CDbl(JunhoAnterior) + !TotalMesFuros
                        If !Mes = 7 Then JulhoAnterior = CDbl(JulhoAnterior) + !TotalMesFuros
                        If !Mes = 8 Then AgostoAnterior = CDbl(AgostoAnterior) + !TotalMesFuros
                        If !Mes = 9 Then SetembroAnterior = CDbl(SetembroAnterior) + !TotalMesFuros
                        If !Mes = 10 Then OutubroAnterior = CDbl(OutubroAnterior) + !TotalMesFuros
                        If !Mes = 11 Then NovembroAnterior = CDbl(NovembroAnterior) + !TotalMesFuros
                        If !Mes = 12 Then DezembroAnterior = CDbl(DezembroAnterior) + !TotalMesFuros
                         .MoveNext
                Loop
             End If
         End With
        
        S_EndOFMessage
        
End Sub

Public Function FAtualizaEstoque(argID As Integer) As Boolean
On Error GoTo ErrorAtualizaEstoque
  'Atualiza o Estoque pela Movimentação
  Dim AxEntradas As Double
  Dim AxSaidas As Double
  Dim axSaidasAjustes As Double
  
  CnnConexao.BeginTrans
               Dim rstEntradas As New ADODB.Recordset
               Dim cmdEntradas As New ADODB.Command
        
               Set cmdEntradas.ActiveConnection = CnnConexao
                   cmdEntradas.CommandText = "SPReturn_PecaEntradas"
               Set rstEntradas = cmdEntradas.Execute(, argID, adCmdStoredProc)
               AxEntradas = 0
               With rstEntradas
                        If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          AxEntradas = IIf(Not IsNull(!Entradas), !Entradas, 0)
                        End If
                        .Close
               End With
              'Saidas Por Ordem de Serviço
               Dim rstSaidas As New ADODB.Recordset
               Dim cmdSaidas As New ADODB.Command

               Set cmdSaidas.ActiveConnection = CnnConexao
                   cmdSaidas.CommandText = "SPReturn_PecaSaidas"
               Set rstSaidas = cmdSaidas.Execute(, argID, adCmdStoredProc)
               AxSaidas = 0
               With rstSaidas
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       AxSaidas = IIf(Not IsNull(!Saidas), !Saidas, 0)
                    End If
                    .Close
               End With
               
               'Saidas Por Ajustes
               Set cmdSaidas.ActiveConnection = CnnConexao
                   cmdSaidas.CommandText = "SPReturn_PecaSaidasAjustes"
               Set rstSaidas = cmdSaidas.Execute(, argID, adCmdStoredProc)
               axSaidasAjustes = 0
               With rstSaidas
                   If .RecordCount > 0 Then
                      .MoveLast: .MoveFirst
                      axSaidasAjustes = IIf(Not IsNull(!SaidasAjustes), !SaidasAjustes, 0)
                   End If
                   .Close
               End With
               AxSaidas = AxSaidas + axSaidasAjustes
               
               CnnConexao.Execute "Update Cadastro_Peças " & _
                                  "Set EstoqueEntrada = " & AxEntradas & _
                                  ", EstoqueSaida = " & AxSaidas & _
                                  " Where Cadastro_Peças.ID_Peça =" & argID
 CnnConexao.CommitTrans
              
                FAtualizaEstoque = True
                Exit Function
ErrorAtualizaEstoque:
            CnnConexao.RollbackTrans
            S_ErroBox "Erro na atualiza do Estoque!", _
                       "Estoque não foi atualizado", _
                       "Consistencia de Dados"
            FAtualizaEstoque = False
End Function




