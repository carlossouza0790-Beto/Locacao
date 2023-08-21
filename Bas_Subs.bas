Attribute VB_Name = "BasSubs"
Option Explicit
Dim pContadorLoop As Integer
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long


#If Win16 Then
    Type RECT
        Left As Integer
        Top As Integer
        Right As Integer
        Bottom As Integer
    End Type
#Else
    Type RECT
        Left As Long
        Top As Long
        Right As Long
        Bottom As Long
    End Type
#End If

'User and GDI Functions for Explode/Implode to work

#If Win16 Then
    Declare Sub GetWindowRect Lib "User" (ByVal hwnd As Integer, lpRect As RECT)
    Declare Function GetDC Lib "User" (ByVal hwnd As Integer) As Integer
    Declare Function ReleaseDC Lib "User" (ByVal hwnd As Integer, ByVal hdc As Integer) As Integer
    Declare Sub SetBkColor Lib "GDI" (ByVal hdc As Integer, ByVal crColor As Long)
    Declare Sub Rectangle Lib "GDI" (ByVal hdc As Integer, ByVal X1 As Integer, ByVal Y1 As Integer, ByVal X2 As Integer, ByVal Y2 As Integer)
    Declare Function CreateSolidBrush Lib "GDI" (ByVal crColor As Long) As Integer
    Declare Function SelectObject Lib "GDI" (ByVal hdc As Integer, ByVal hObject As Integer) As Integer
    Declare Sub DeleteObject Lib "GDI" (ByVal hObject As Integer)
#Else
    Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
    Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
    Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
    Declare Function SetBkColor Lib "gdi32" (ByVal hdc As Long, ByVal crColor As Long) As Long
    Declare Function Rectangle Lib "gdi32" (ByVal hdc As Long, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long) As Long
    Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
    Declare Function SelectObject Lib "user32" (ByVal hdc As Long, ByVal hObject As Long) As Long
    Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
#End If
      

Sub PosicionaMouse()
  SetCursorPos 50, 200
End Sub
Rem *** CAIXA DE MENSAGEM DE ERROS EM MSGBOX ********************************
Public Sub S_ErroBox(argAtencion As String, argSolucion As String, argTitule As String)
       Screen.MousePointer = vbDefault
       MsgBox "ATENÇÃO:" & vbCrLf & _
                  argAtencion & vbCrLf & vbCrLf & _
                  "POSSÍVEL SOLUÇÃO:" & vbCrLf & argSolucion, _
                  vbInformation + vbMsgBoxHelpButton, _
                  argTitule
                  
End Sub
Rem *************************************************************************

Rem *** CAIXA DE MENSAGEM DE ERROS EM MSGBOX ********************************
Public Sub S_ErroBoxEmail(argAtencion As String, argSolucion As String, argTitule As String, argFunction As String, argNumberErr As Long)
       Screen.MousePointer = vbDefault
       MsgBox "ATENÇÃO:" & vbCrLf & _
                  argAtencion & vbCrLf & vbCrLf & _
                  "POSSÍVEL SOLUÇÃO:" & vbCrLf & argSolucion, _
                  vbInformation + vbMsgBoxHelpButton, _
                  argTitule
End Sub
Rem *************************************************************************

Rem *** MESSAGE IN THE LINE THE STATUS FOR WINDOWS ***
Public Sub S_Message(Mensagem As String)
       Screen.MousePointer = vbHourglass
       HBSLoc.StatusBarMDI.Panels(3).Text = Mensagem
End Sub
Rem ********************************************

Rem *** Limpa mensagem na linha de status da tela principal
Public Sub S_EndOFMessage()
       Screen.MousePointer = vbDefault
       HBSLoc.StatusBarMDI.Panels(3).Text = EmpresaNome
End Sub
Rem *** Limpa mensagem na linha de status da tela principal
Public Sub S_EndOFMessagePDV(argForm As Form)
       Screen.MousePointer = vbDefault
End Sub
Rem ***

Rem *** SAVE IN THE FILE INI ***
Public Sub S_WriteINI(FileName As String, Section As String, Key As String, Text As String)
       WritePrivateProfileString Section, Key, Text, FileName
End Sub
Rem **********************

Rem *** ON licenca for system ***
Public Sub S_ONLicence(Codigo As String)
         Dim Chave As String
         
         Chave = Left(Codigo, 8)
         If Command = "Ativar" Then
            SaveSetting "Aplicativo", "Security", Chave, Codigo
         Else
             S_ErroBox "Pedido de liberação não foi concluido", _
                           "Parametro de liberação não confere...", _
                           "Validação de licença."
             End
         End If
End Sub

Rem *** OFFLICENCE FOR SYSTEM ***
Public Sub S_OffLicence(data As Date)
        'Desativa o programa na data informada
        Dim Chave As String
        
        'Gera a chave com base no codigo identificador do usuario
        Chave = Left(GUI, 8)
        
        'Se a chave for invalida encerra a aplicação
        If GetSetting("Aplicativo", "Security", Chave, GUI) <> GUI Then
           S_ErroBox "Não é possivel executar a aplicação devido a alteração na licença de uso", _
                          "Entre em contado com o suporte técnico para validar sua licença de uso", _
                          "Erro de Validação de chave : A-1"
           End
        End If
        
        'Se a data expirar, desativa o aplicativo
        If Date >= data Then
           'grava um valor invalido na chave do registro
           SaveSetting "Aplicativo", "Security", Chave, "A-1"
           MsgBox "SEM LICENÇA DE USO", vbExclamation + vbOKOnly, "Erro Interno"
           End
        End If
End Sub
Rem *****************************

Rem *** VERIFICANDO O REGISTRO DO SISTEMA ***
Public Sub S_RegisterSystem()
         If Dir(App.Path & "\Inicializador.ini") = vbNullString Then
             'ToolsRegister.Show
             S_LockAccessUser False
         Else
              S_ErroBox "SISTEMA SEM REGISTRO...", _
                            "Devido o sistema não ter registro o mesmo será PARALISADO...", _
                            "Sistema de segurança..."
              HBSLoc.Caption = HBSLoc.Caption & " - SISTEMA SEM REGISTRO."
              S_Message "SISTEMA SEM REGISTRO..."
              S_LockAccessUser False
         End If
         
         S_EndOFMessage
End Sub
Rem ******************************************

Rem *** TRAVA OPÇÕE PARA O USUARIO **********
Public Sub S_LockAccessUser(aFlag As Boolean)
       'menu principal - pop
       'HBSLoc.Cadastros.Enabled = aFlag
       'menu principal - botoes
       HBSLoc.ToolBarMenu.Buttons(1).Enabled = aFlag
       'HBSLoc.tooPrincipal.Buttons(2).Enabled = aFlag
       'HBSLoc.tooPrincipal.Buttons(3).Enabled = aFlag
       'HBSLoc.tooPrincipal.Buttons(4).Enabled = aFlag
End Sub
Rem *****************************************

Rem *** CENTER FORMS SON **********************************************
Public Sub S_CenterFormsSon(pMDI As Form, pTela As Form, pDiferenca As Integer)
        pTela.Left = (pMDI.Width - pTela.Width) / 2
        pTela.Top = ((pMDI.Height - pTela.Height) / 2) - pDiferenca
End Sub
Rem *****************************************************************

Rem *** NEW NULL FOR FIELDS **************************************************
Public Sub S_NewFields(aForm As Form)
       Dim Controles As Control
       
       For Each Controles In aForm.Controls
           If TypeOf Controles Is TextBox Or TypeOf Controles Is ComboBox Then
              Controles.Text = vbNullString
           End If
       Next
End Sub
Rem ***************************************************************************


Rem *** IT INFORMS COMPLIMENTS TO THE USER ************************************
Public Sub S_Compliments()
       If time$ > "19:00:00" Then
          HBSLoc.StatusBarMDI.Panels(1).Text = "Boa Noite..."
       ElseIf time$ > "12:00:00" Then
              HBSLoc.StatusBarMDI.Panels(1).Text = "Boa Tarde..."
       ElseIf time$ > "00:00:00" Then
              HBSLoc.StatusBarMDI.Panels(1).Text = "Bom Dia..."
       End If
End Sub
Rem ***************************************************************************

'Rem *** SUB PARA LIGAR E DESLIGAR BOTOES ***
'Public Sub S_ButtonOnOff(aForm As Form, aButton As Toolbar, aFlag As Boolean)
'       Dim a As Integer
'       Dim Controles As Control
'
'       For a = 1 To aButton.Buttons.Count - 1
'           aButton.Buttons(a).Enabled = aFlag
'       Next
'
'       For Each Controles In aForm.Controls
'           If TypeOf Controles Is TextBox Or TypeOf Controles Is Combo Then
'              Controles.Enabled = aFlag
'           End If
'       Next
'End Sub
'Rem *******************************************

Rem *** CONTROLA AS TECLAS DE ATALHOS NAS JANELAS DE TRABALHOS ******************
Public Sub S_ShotCutKey(aShotCurt As Boolean, aPosition As Long, aRecords As Long, aFrom As Form)
       Dim aControl As Integer
       
       For aControl = 1 To aFrom.StatusBarShotCut.Panels.Count - 1
           aFrom.StatusBarShotCut.Panels(aControl).Visible = aShotCurt
       Next
       aFrom.StatusBarShotCut.Panels(aFrom.StatusBarShotCut.Panels.Count).Text = "Reg.: " & CStr(aPosition) & "/" & CStr(aRecords)
End Sub
Rem ************************************************************************

Rem *** CONTROLA TODOS OS BOTOES EM FORMULARIOS ************
Public Sub S_Buttom(aAction As String, aActive As Boolean, aForm As Form)
       On Error GoTo errSbuttom
       
       Select Case UCase(aAction)
              Case "IO" 'gravação e leitura
'                   aForm.ToolBarMenu.Buttons(10).Enabled = aActive
'                   aForm.ToolBarMenu.Buttons(11).Enabled = aActive
'
'                   aForm.StatusBarShotCut.Panels(2).Enabled = aActive
'                   aForm.StatusBarShotCut.Panels(3).Enabled = aActive
              Case "E" 'pesquisa
                    aForm.ToolBarMenu.Buttons(1).Enabled = aActive
                    aForm.ToolBarMenu.Buttons(2).Enabled = aActive
                    aForm.ToolBarMenu.Buttons(3).Enabled = aActive
                    aForm.ToolBarMenu.Buttons(4).Enabled = aActive
                    aForm.ToolBarMenu.Buttons(6).Enabled = aActive
                    aForm.ToolBarMenu.Buttons(8).Enabled = True
                    aForm.ToolBarMenu.Buttons(10).Enabled = aActive
                    aForm.ToolBarMenu.Buttons(11).Enabled = aActive
                    aForm.ToolBarMenu.Buttons(12).Enabled = aActive
                    aForm.ToolBarMenu.Buttons(13).Enabled = True
              Case "O" 'operadores
                    aForm.ToolBarMenu.Buttons(10).Enabled = aActive
                    aForm.ToolBarMenu.Buttons(11).Enabled = aActive
                    aForm.ToolBarMenu.Buttons(12).Enabled = aActive
                    
                    If IniRegisterSuportShortcutKey Then
                       aForm.statStatus.Panels(1).Enabled = aActive
                       aForm.statStatus.Panels(2).Enabled = aActive
                       aForm.statStatus.Panels(3).Enabled = aActive
                       aForm.statStatus.Panels(4).Enabled = aActive
                    End If
              Case "N" 'Navegadores
                    aForm.ToolBarMenu.Buttons(1).Enabled = aActive
                    aForm.ToolBarMenu.Buttons(2).Enabled = aActive
                    aForm.ToolBarMenu.Buttons(3).Enabled = aActive
                    aForm.ToolBarMenu.Buttons(4).Enabled = aActive
              Case "ON" 'Ativos
                    Let pContadorLoop = 0
                    For pContadorLoop = 1 To aForm.ToolBarMenu.Buttons.Count
                        aForm.ToolBarMenu.Buttons(pContadorLoop).Enabled = aActive
                    Next
                    
                    If IniRegisterSuportShortcutKey Then
                       aForm.statStatus.Panels(1).Enabled = aActive
                       aForm.statStatus.Panels(2).Enabled = aActive
                       aForm.statStatus.Panels(3).Enabled = aActive
                       aForm.statStatus.Panels(4).Enabled = aActive
                    End If
              Case "OFF" 'Desativar
                    Let pContadorLoop = 0
                    For pContadorLoop = 1 To aForm.ToolBarMenu.Buttons.Count
                        aForm.ToolBarMenu.Buttons(pContadorLoop).Enabled = aActive
                    Next
                    aForm.ToolBarMenu.Buttons(13).Enabled = True
       End Select
       Exit Sub
       
errSbuttom:
        Resume Next
End Sub
Rem *******************************************************

Rem *** FIND IN THE COMBOBOX STRING ***
Public Sub S_FindComboBox(aForm As Form, aFind As String, aList As ListBox)
       Dim lSearch As String
       Dim lSearchlen As Integer
       Dim i As Integer
       
       lSearch = UCase(aFind)
       lSearchlen = Len(lSearch)
       If lSearchlen Then
          For i = 0 To aList.ListCount - 1
              If UCase(Left(aList.List(i), lSearchlen)) = lSearch Then
                 aList.ListIndex = i
                 aList.Selected(i) = True
                 Exit For
              End If
          Next
       End If
End Sub
Rem ***********************************

Rem *** ATIVA A ORDENAÇÃO DE CAMPOS PARA O LISTVIEW ***
Public Sub S_SortKeyListView(aListView As ListView, aColumn As Integer)
       If aListView.SortKey <> aColumn Then
          aListView.SortKey = aColumn
          aListView.SortOrder = lvwAscending
       Else
          aListView.SortOrder = IIf(aListView.SortOrder = lvwAscending, lvwDescending, lvwAscending)
       End If
       aListView.Sorted = True
End Sub
Rem ****************************************************

Rem *** MARCA A LINHA SELECIONADA PELO USUARIO NA GRADE ***********************
Public Sub S_SelecOfGrid(LinhaAtual As Integer, GradeFlex As MSHFlexGrid)
       Dim xColunasGrade
       S_FlexColor &HC0C0C0, &HFFFFFF, GradeFlex
        
       If LinhaAtual = 0 Then Exit Sub
       GradeFlex.Row = LinhaAtual
       GradeFlex.FillStyle = flexFillSingle
       For xColunasGrade = 0 To GradeFlex.Cols - 1
           With GradeFlex
                .Col = xColunasGrade
                .CellBackColor = vbYellow
           End With
       Next
       GradeFlex.Row = LinhaAtual
End Sub
Public Sub S_AlteraCorGrid(LinhaAtual As Integer, GradeFlex As MSHFlexGrid)
       Dim xColunasGrade
       S_FlexColor &HC0C0C0, &HFFFFFF, GradeFlex
        
       If LinhaAtual = 0 Then Exit Sub
       GradeFlex.Row = LinhaAtual
       GradeFlex.FillStyle = flexFillSingle
       For xColunasGrade = 0 To GradeFlex.Cols - 1
           With GradeFlex
                .Col = xColunasGrade
                .CellBackColor = vbRed
           End With
       Next
       GradeFlex.Row = LinhaAtual
End Sub
Rem *****************************************************************************

Rem *** controla cores na grade de visualizacao
Public Sub S_FlexColor(lCorPar As Long, lCorImpar As Long, argFlex As MSHFlexGrid)
       Dim iLinha As Integer, iColuna As Integer
       argFlex.FillStyle = flexFillRepeat
       For iLinha = 1 To argFlex.Rows - 1
           With argFlex
                .Row = iLinha
                If F_EImpar(iLinha) Then 'Se a linha for impar:
                   For iColuna = 0 To .Cols - 1 'Seleciona a partir da primeira coluna
                       .Col = iColuna
                       .CellBackColor = lCorImpar
                   Next
                Else
                   For iColuna = 0 To .Cols - 1 'Seleciona a partir da primeira coluna
                       .Col = iColuna
                       .CellBackColor = lCorPar
                   Next
                End If
           End With
       Next
       argFlex.FillStyle = flexFillSingle
End Sub
Rem ***

Rem *** DEFINE TODAS AS OPCOES PARA JANELA DE RELATÓRIOS ***
Public Sub S_ImpPreview()
       ToolsIimpression.CRViewerRelatorios.EnableCloseButton = IniReportPropertiesCloseButton
       ToolsIimpression.CRViewerRelatorios.EnableExportButton = IniReportPropertiesExportButton
       ToolsIimpression.CRViewerRelatorios.EnableGroupTree = IniReportPropertiesGroupTree
       ToolsIimpression.CRViewerRelatorios.EnableNavigationControls = IniReportPropertiesNavigationControls
       ToolsIimpression.CRViewerRelatorios.EnablePrintButton = IniReportPropertiesPrintButton
       ToolsIimpression.CRViewerRelatorios.EnableProgressControl = IniReportPropertiesProgressControl
       ToolsIimpression.CRViewerRelatorios.EnableRefreshButton = IniReportPropertiesRefreshButton
       ToolsIimpression.CRViewerRelatorios.EnableSearchControl = IniReportPropertiesSearchControl
       ToolsIimpression.CRViewerRelatorios.EnableSearchExpertButton = IniReportPropertiesSearchExpertButton
       ToolsIimpression.CRViewerRelatorios.EnableSelectExpertButton = IniReportPropertiesSelectExpertButton
       ToolsIimpression.CRViewerRelatorios.EnableStopButton = IniReportPropertiesStopButton
       ToolsIimpression.CRViewerRelatorios.EnableZoomControl = IniReportPropertiesZoomControl
End Sub
Rem *********************************************************

Rem *** CENTRALIZA FORMS FILHOS **********************************************
Public Sub S_CentralizaWin(pMDI As Form, pTela As Form, pDiferenca As Integer)
       pTela.Left = (pMDI.Width - pTela.Width) / 2
       pTela.Top = ((pMDI.Height - pTela.Height) / 2) - pDiferenca
End Sub
Rem **************************************************************************

'Rem *** MODULE FOR PRINTER REPORTS ***************************
Public Sub S_Reports(aEstrutura As String, aTable As String, argOpcao As Boolean, argID As Integer)
       Dim CaminhoEstrutura As String
       
       Let CaminhoEstrutura = IniPathStructureReport & Trim(aEstrutura)
       If argOpcao Then
           If Dir(CaminhoEstrutura) = vbNullString Then
               S_ErroBox "Estrutura não localizada...", _
                         "A Estrutura do relatório não foi localizado no caminho <<" & IniPathStructureReport & ">>", _
                         "Validação de caminho..."
               Exit Sub
            End If

            S_Message "Carregando View do Relatório..."
            Set pCrystalReport = pCrystalApplication.OpenReport(CaminhoEstrutura)

            Set pCrystalDatabase = pCrystalReport.Database
            Set pCrystalDatabaseTables = pCrystalDatabase.Tables

            S_Message "Parametros redefinidos pelo sistema..."
            S_ImpPreview

            S_Message "Verificando localização da base de dados..."
            For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                 pCrystalDatabaseTable.Location = IniPathDataBase
            Next

            pCrystalReport.RecordSelectionFormula = "{" & aTable & ".FlagExclusao}=False"
            pCrystalReport.FormulaFields.GetItemByName("ParameterMarketing").Text = "'" & IniReportParameterMarketing & "'"
            pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & IniReportParameterObservation & "'"
            pCrystalReport.FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", "'False'")
            'pCrystalReport.FormulaFields.GetItemByName("FlagImagem").Text = IIf(IniReportEffectDisplayLogotipo, "'True'", "'False'")
            ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
            ToolsIimpression.CRViewerRelatorios.ViewReport
            
        Else
            ToolsReport.Show
        End If

        S_EndOFMessage
End Sub
Rem **********************************************************

Rem *** SUB PARA LIGAR E DESLIGAR BOTOES ***
Public Sub S_ButtonOnOff(aForm As Form, aButton As ToolBar, aShot As StatusBar, aFlag As Boolean)
        Dim CountButton As Integer
        Dim CountShot As Integer
        Dim Controles As Control
       
        For CountButton = 1 To aButton.Buttons.Count - 1 '15
             aButton.Buttons(CountButton).Enabled = aFlag
        Next
              
        For Each Controles In aForm.Controls
             If TypeOf Controles Is TextBox Or TypeOf Controles Is Combo Then
                Controles.Enabled = aFlag
             End If
        Next
        
        For CountShot = 1 To aShot.Panels.Count - 2
             aShot.Panels(CountShot).Enabled = aFlag
        Next
End Sub
Rem *******************************************

Rem *** MARCA CELULA ATIVA *********************************************
Public Sub S_ToMarkActiveCell(Coluna As Integer, Linha As Integer, Grade As MSHFlexGrid)
       On Error GoTo ErrorMarkActiveCell
        
        Dim Forloop As Integer
        Dim SimNao As Boolean
        Dim CorAUsar
        Let SimNao = True

        Let CorAUsar = IIf(F_EImpar(Linha - 1), &H8000000F, &H80000005)
        Grade.Row = IIf((Linha - 1) = 0, 1, Linha - 1)
        Grade.CellBackColor = CorAUsar
        
        Let CorAUsar = IIf(F_EImpar(Linha), &H8000000F, &H80000005)
       ' For Forloop = 0 To Grade.Cols - 1
       '     Grade.Col = Forloop
       '     Grade.CellBackColor = CorAUsar
       ' Next
        
        Grade.Row = Linha
        Grade.Col = Coluna: Grade.CellBackColor = RGB(255, 255, 0)
        
ErrorMarkActiveCell:
        S_EndOFMessage
End Sub
Rem ********************************************************************

Rem *** IMAGEM NO FUNDO DA LISTVIEW (ZEBRADO) **************************
Public Sub S_ListViewColor(aForm As Form, aListView As ListView, aPicture As PictureBox)
         Dim CountCores As Integer
         
         On Error GoTo errS_ListViewColor
         
         S_Message "Configura cores"
                         With aPicture
                                .BackColor = aListView.BackColor
                                .ScaleMode = vbTwips
                                .BorderStyle = vbBSNone
                                .AutoRedraw = True
                                .Visible = False
                                
                                .Width = aListView.Width
                                .Height = aListView.ListItems(1).Height * (aListView.ListItems.Count)
                                .ScaleHeight = aListView.ListItems.Count
                                .ScaleWidth = 1
                                .DrawWidth = 1
                                .Cls
                         
                                For CountCores = 1 To aListView.ListItems.Count
                                     If CountCores Mod 2 = 0 Then
                                        aPicture.Line (0, CountCores - 1)-(1, CountCores), RGB(192, 223, 229), BF 'RGB(199, 202, 208), BF
                                     Else
                                        aPicture.Line (0, CountCores - 1)-(1, CountCores), RGB(255, 255, 255), BF
                                     End If
                                Next
                         End With
                         
                        'aListView.Picture = aPicture.Image
errS_ListViewColor:
         S_EndOFMessage
End Sub

Public Sub S_FlexGridColor(aGrid As MSHFlexGrid)
       Dim intX As Integer
       With aGrid
                If (.Rows - 1) Mod 2 = 0 Then 'for Even number Rows
                     For intX = 0 To .Cols - 1
                       .Row = .Rows - 1
                       .Col = intX
                       .CellBackColor = &HFFCC99
                     Next intX
                Else 'for Odd number Rows
                     For intX = 0 To .Cols - 1
                       .Row = .Rows - 1
                       .Col = intX
                       .CellBackColor = &HCCFFBB
                     Next intX
                End If
         End With
End Sub
Public Sub S_FlexGridColorFinanceiro(aGrid As MSHFlexGrid)
       Dim intX As Integer
       With aGrid
                If (.Rows - 1) Mod 2 = 0 Then 'for Even number Rows
                     For intX = 0 To .Cols - 1
                       .Row = .Rows - 1
                       .Col = intX
                       .CellBackColor = &HFFCC99
                     Next intX
                Else 'for Odd number Rows
                     For intX = 0 To .Cols - 1
                       .Row = .Rows - 1
                       .Col = intX
                       .CellBackColor = &HCCFFBB
                     Next intX
                End If
         End With
End Sub

Rem *** MARCA CELULAR ATIVA *********************************************
Public Sub S_ToMarkRowsActive(Linha As Integer, Grade As MSHFlexGrid)
        On Error GoTo errS_ToMarkRowsActive
        
        Dim CountColuna As Integer
        
        S_FlexColor RGB(223, 220, 220), RGB(255, 255, 255), Grade
        
        Grade.Row = Linha
        For CountColuna = 0 To Grade.Cols - 1
            Grade.Col = CountColuna
            Grade.CellBackColor = RGB(255, 233, 85)
        Next
        Exit Sub
        
errS_ToMarkRowsActive:
                      Exit Sub
End Sub
Rem ********************************************************************

Rem *** GRAVA AS MENSAGEM DO SISTEMA ***
Public Sub S_SaveMessage(argAtencion As String, argSolution As String, argTitule As String, argDate As Date, argTime As Date, argUser As Integer)

       Exit Sub

       On Error GoTo GoS_SaveMessage
       CnnConexao.Execute ("insert into System_HistoricoDeMensagem (Atencao, Solucao, Titulo, DataCadastro, HoraCadastro, ID_Usuario) " & _
                           " Values (" & argAtencion & ", " & argSolution & ", " & argTitule & ", " & Format(Date, cMaskDateSql) & ", " & Format(time, "hh:mm:ss") & ", " & argUser)
       Exit Sub
       
GoS_SaveMessage:
        If IniRegisterSuportEmailErr Then
            S_ErroBoxEmail "Houve uma falha na gravação de mensagem do sistema", _
                           "O sistema esta notificando o suporte via e-mail", _
                           "Validação de bloqueio", "S_SaveMessage", Err.Number
        End If
End Sub
Rem ************************************

Rem *** CONTROLA AS TECLAS DE ATALHOS NAS JANELAS DE TRABALHOS ******************
Public Sub S_ShotCutKeyBaseboard(argPosition As Long, argRecords As Long, argFrom As Form)
       Dim aControl As Integer
       argFrom.McroundbuttonRodape.Caption = "Reg.: " & CStr(argPosition) & "/" & CStr(argRecords)
End Sub
Rem ************************************************************************

Rem *** APLICA COR NO BACKCOLOR DOS OBJETOS DO FORM ***
Public Sub S_BackColor(argForm As Form)
       On Error Resume Next
       
       Dim Controles As Control
       
       argForm.BackColor = RGB(192, 223, 239)
       For Each Controles In argForm.Controls
           If TypeOf Controles Is Frame Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is Label Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is CommandButton Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is mcroundbutton Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is OptionButton Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is ListBox Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is CheckBox Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is PictureBox Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is DirListBox Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is DriveListBox Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is FileListBox Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is MonthView Then
              Controles.MonthBackColor = RGB(192, 223, 239)
              Controles.TitleBackColor = RGB(146, 198, 226)
           End If
           If TypeOf Controles Is MSHFlexGrid Then
              Controles.BackColorBkg = RGB(192, 223, 239)
              Controles.BackColorFixed = RGB(192, 223, 239)
           End If
           If TypeOf Controles Is SSTab Then
              With Controles
                   SetStyle .hwnd, cSolidColor
                   SetSolidColor .hwnd, RGB(192, 223, 239)
                   SSTabSubclass .hwnd
                   RedrawWindow .hwnd, ByVal 0&, ByVal 0&, &H1
              End With
            End If
       Next
       argForm.mcpbarProgress.BackColor = RGB(192, 223, 239)
End Sub
Rem ***************************************************
Public Sub S_BackColorPDV(argForm As Form)
       On Error Resume Next
       
       Dim Controles As Control
       
       argForm.BackColor = RGB(50, 50, 205)
       
       For Each Controles In argForm.Controls
           
           If TypeOf Controles Is Frame Then Controles.BackColor = RGB(50, 50, 205)
           If TypeOf Controles Is Label Then Controles.BackColor = RGB(50, 50, 205)
           If TypeOf Controles Is CommandButton Then Controles.BackColor = RGB(50, 50, 205)
           If TypeOf Controles Is ComboBox Then Controles.BackColor = RGB(50, 50, 205)
           If TypeOf Controles Is mcroundbutton Then Controles.BackColor = RGB(50, 50, 205)
           If TypeOf Controles Is OptionButton Then Controles.BackColor = RGB(50, 50, 205)
           If TypeOf Controles Is ListBox Then Controles.BackColor = RGB(50, 50, 205)
           If TypeOf Controles Is CheckBox Then Controles.BackColor = RGB(50, 50, 205)
           If TypeOf Controles Is PictureBox Then Controles.BackColor = RGB(50, 50, 205)
           If TypeOf Controles Is DirListBox Then Controles.BackColor = RGB(50, 50, 205)
           If TypeOf Controles Is DriveListBox Then Controles.BackColor = RGB(50, 50, 205)
           If TypeOf Controles Is FileListBox Then Controles.BackColor = RGB(50, 50, 205)
           If TypeOf Controles Is MonthView Then
              Controles.MonthBackColor = RGB(50, 50, 205)
              Controles.TitleBackColor = RGB(146, 198, 226)
           End If
           If TypeOf Controles Is MSHFlexGrid Then
              Controles.BackColorBkg = RGB(50, 50, 205)
              Controles.BackColorFixed = RGB(50, 50, 205)
           End If
           If TypeOf Controles Is SSTab Then
              With Controles
                   SetStyle .hwnd, cSolidColor
                   SetSolidColor .hwnd, RGB(50, 50, 205)
                   SSTabSubclass .hwnd
                   RedrawWindow .hwnd, ByVal 0&, ByVal 0&, &H1
              End With
            End If
       Next
       argForm.mcpbarProgress.BackColor = RGB(50, 50, 205)
End Sub

Public Sub S_BackColorBranco(argForm As Form)
       On Error Resume Next
       
       Dim Controles As Control
       
       argForm.BackColor = RGB(255, 255, 255)
       For Each Controles In argForm.Controls
           If TypeOf Controles Is Frame Then Controles.BackColor = RGB(255, 255, 255)
           If TypeOf Controles Is Label Then Controles.BackColor = RGB(255, 255, 255)
           If TypeOf Controles Is CommandButton Then Controles.BackColor = RGB(255, 255, 255)
           If TypeOf Controles Is mcroundbutton Then Controles.BackColor = RGB(255, 255, 255)
           If TypeOf Controles Is OptionButton Then Controles.BackColor = RGB(255, 255, 255)
           If TypeOf Controles Is ListBox Then Controles.BackColor = RGB(255, 255, 255)
           If TypeOf Controles Is CheckBox Then Controles.BackColor = RGB(255, 255, 255)
           If TypeOf Controles Is PictureBox Then Controles.BackColor = RGB(255, 255, 255)
           If TypeOf Controles Is DirListBox Then Controles.BackColor = RGB(255, 255, 255)
           If TypeOf Controles Is DriveListBox Then Controles.BackColor = RGB(255, 255, 255)
           If TypeOf Controles Is FileListBox Then Controles.BackColor = RGB(255, 255, 255)
           If TypeOf Controles Is MonthView Then
              Controles.MonthBackColor = RGB(255, 255, 255)
              Controles.TitleBackColor = RGB(146, 198, 226)
           End If
           If TypeOf Controles Is MSHFlexGrid Then
              Controles.BackColorBkg = RGB(255, 255, 255)
              Controles.BackColorFixed = RGB(255, 255, 255)
           End If
           If TypeOf Controles Is SSTab Then
              With Controles
                   SetStyle .hwnd, cSolidColor
                   SetSolidColor .hwnd, RGB(255, 255, 255)
                   SSTabSubclass .hwnd
                   RedrawWindow .hwnd, ByVal 0&, ByVal 0&, &H1
              End With
            End If
       Next
       argForm.mcpbarProgress.BackColor = RGB(255, 255, 255)
End Sub
Rem ***************************************************


Rem *** SISTEMA DE AJUDA ***
Public Sub S_Help(argMe As Form)
       On Error GoTo GoS_Help
       
        If Trim(IniPathSystemOfHelp) = vbNullString Then
           S_ErroBox "A Pasta dos arquivos de ajuda não foi localizada.", _
                     "Informe-se ao suporte como obter os arquivos de ajuda.", _
                     "Sistema de Ajuda."
           GoTo GoS_Help
        End If
        
        If Right$(IniPathSystemOfHelp, 1) <> "\" Then IniPathSystemOfHelp = IniPathSystemOfHelp & "\"

        If Dir(IniPathSystemOfHelp & "Principal.*") = vbNullString Then
           S_ErroBox "Estrutura do arquivo de Ajuda não foi encontrado...", _
                     "Informe-se ao suporte sobre a estrutura dos arquivos de ajuda.", _
                     "Sistema de Ajuda."
           GoTo GoS_Help
        End If

       ' ToolsAjuda.Show
        
        S_EndOFMessage
        Exit Sub
       
       
GoS_Help:
        If IniRegisterSuportEmailErr Then
            S_ErroBoxEmail "Houve uma falha no Sistema de Ajuda.", _
                           "O sistema esta notificando o suporte via e-mail", _
                           "Sistema de Ajuda", "S_SaveMessage", Err.Number
        End If
End Sub
Rem ************************

Rem *** ATIVA E DESATIVA O BOTÕES ***
Public Sub S_LockButton(argMe As Form, argFlag As Boolean)
        argMe.mcroundbuttonMenu(6).Enabled = argFlag
        argMe.mcroundbuttonMenu(7).Enabled = argFlag
End Sub
Rem *********************************

Rem *** COLOCA OS TOOLTIPTEXT NAS CAIXAS ***
Public Sub S_ToolsTipText(argForm As Form, argTitule As String, argSex As Boolean)
       Dim arrayButtons() As String
       Dim CountFor As Integer
       Dim AmountButtons As Integer
       
       Let AmountButtons = argForm.mcroundbuttonMenu.Count - 1
       ReDim arrayButtons(AmountButtons)
       arrayButtons(0) = "Ir para " & IIf(argSex, "a", "o") & " primeir" & IIf(argSex, "a", "o") & " " & argTitule
       arrayButtons(1) = "Ir para " & IIf(argSex, "a", "o") & " " & argTitule & " Anterior"
       arrayButtons(2) = "Ir para " & IIf(argSex, "a", "o") & " Próxim" & IIf(argSex, "a", "o") & " " & argTitule
       arrayButtons(3) = "Ir para " & IIf(argSex, "a", "o") & " Últim" & IIf(argSex, "a", "o") & " " & argTitule
       arrayButtons(4) = "Permite visualizar relatórios."
       arrayButtons(5) = "Permite pesquisa mais informações."
       arrayButtons(6) = "Permite excluir " & argTitule & " atual."
       arrayButtons(7) = "Permite gravar ou alterar um" & IIf(argSex, "a", "") & " " & argTitule & " atual."
       arrayButtons(8) = "Permite limpar todos os campos para uma nova entrada."
       If AmountButtons > 9 Then
          arrayButtons(9) = "Permite limpar todos os campos da ABA atual."
          arrayButtons(10) = "Sair da tela de " & argTitule
       Else
          arrayButtons(9) = "Sair da tela de " & argTitule
       End If
       
       For CountFor = 0 To UBound(arrayButtons) '- 1
           argForm.mcroundbuttonMenu(CountFor).ToolTipText = arrayButtons(CountFor)
       Next
End Sub
Rem ***

Public Sub S_Windows(argForm As Form, argCaption As String, argDescription As String, argSex As Boolean, argToolTipDefault As Boolean)
On Error Resume Next
       'Define o banner
       With argForm.mctopbannerTela
            Set .PictureBackground = HBSLoc.piclogo.Picture
           ' Set .Picture = HBSLoc.PictureBanner.Picture
            .Height = 915
            .BannerCaption = argCaption
            .BannerDescription = argDescription
            .FontCaption = 8
            .FontDescription = 8
       End With
        
       'Define a cor dos controles
       Dim Controles As Control
       
       argForm.BackColor = RGB(192, 223, 239)
       For Each Controles In argForm.Controls
           If TypeOf Controles Is Frame Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is Label Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is CommandButton Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is mcroundbutton Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is OptionButton Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is ListBox Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is CheckBox Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is PictureBox Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is DirListBox Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is DriveListBox Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is FileListBox Then Controles.BackColor = RGB(192, 223, 239)
           If TypeOf Controles Is MSHFlexGrid Then
              Controles.BackColorBkg = RGB(192, 223, 239)
              Controles.BackColorFixed = RGB(192, 223, 239)
           End If
           If TypeOf Controles Is SSTab Then
              With Controles
                   SetStyle .hwnd, cSolidColor
                   SetSolidColor .hwnd, RGB(192, 223, 239)
                   SSTabSubclass .hwnd
                   RedrawWindow .hwnd, ByVal 0&, ByVal 0&, &H1
              End With
            End If
       Next
       
       'Define os TooltipText
       If argToolTipDefault Then
          Dim arrayButtons() As String
          Dim CountFor As Integer
          Dim AmountButtons As Integer
            
          Let AmountButtons = argForm.mcroundbuttonMenu.Count - 1
          ReDim arrayButtons(AmountButtons)
          arrayButtons(0) = "Ir para " & IIf(argSex, "a", "o") & " primeir" & IIf(argSex, "a", "o") & " " & argDescription
          arrayButtons(1) = "Ir para " & IIf(argSex, "a", "o") & " " & argDescription & " Anterior"
          arrayButtons(2) = "Ir para " & IIf(argSex, "a", "o") & " Próxim" & IIf(argSex, "a", "o") & " " & argDescription
          arrayButtons(3) = "Ir para " & IIf(argSex, "a", "o") & " Últim" & IIf(argSex, "a", "o") & " " & argDescription
          arrayButtons(4) = "Permite visualizar relatórios."
          arrayButtons(5) = "Permite pesquisa mais informações."
          arrayButtons(6) = "Permite excluir " & argDescription & " atual."
          arrayButtons(7) = "Permite gravar ou alterar um" & IIf(argSex, "a", "") & " " & argDescription & " atual."
          arrayButtons(8) = "Permite limpar todos os campos para uma nova entrada."
          If AmountButtons > 9 Then
             arrayButtons(9) = "Permite limpar todos os campos da ABA atual."
             arrayButtons(10) = "Sair da tela de " & argDescription
          Else
             arrayButtons(9) = "Sair da tela de " & argDescription
          End If
            
          For CountFor = 0 To UBound(arrayButtons) '- 1
              argForm.mcroundbuttonMenu(CountFor).ToolTipText = arrayButtons(CountFor)
          Next
       End If
End Sub
Rem ****************************************

'Rem *** MODULE FOR PRINTER REPORTS ***************************
Public Sub S_ReportsFinanceiros(aEstrutura As String, aTable As String, argOpcao As Boolean, argID As Integer)
       If argOpcao Then
           If Dir(IniPathStructureReport & Trim(aEstrutura)) = vbNullString Then
               S_ErroBox "Estrutura não localizada...", _
                         "A Estrutura do relatório não foi localizado no caminho <<" & IniPathStructureReport & ">>", _
                         "Validação de caminho..."
               Exit Sub
            End If

            S_Message "Carregando View do Relatório..."
            Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & aEstrutura)

            Set pCrystalDatabase = pCrystalReport.Database
            Set pCrystalDatabaseTables = pCrystalDatabase.Tables

            S_Message "Parametros redefinidos pelo sistema..."
            S_ToolsIimpression

            S_Message "Verificando localização da base de dados..."
            For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                 pCrystalDatabaseTable.Location = IniPathDataBase
            Next

            pCrystalReport.RecordSelectionFormula = "{" & aTable & ".FlagExclusao}=False"
            pCrystalReport.FormulaFields.GetItemByName("Propaganda").Text = "'" & IniReportParameterMarketing & "'"
            'pCrystalReport.FormulaFields.GetItemByName("Observacao").Text = "'" & IniReportParameterObservation & "'"
            pCrystalReport.FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", vbNullString)
            pCrystalReport.FormulaFields.GetItemByName("FlagImagem").Text = IIf(IniReportEffectDisplayLogotipo, "'True'", vbNullString)
            ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
            ToolsIimpression.CRViewerRelatorios.ViewReport
            Set pCrystalReport = Nothing
            Set pCrystalDatabase = Nothing
            Set pCrystalDatabaseTables = Nothing
            Set pCrystalSubReport = Nothing

        Else
            EventosRelatorios.Show
        End If

        S_EndOFMessage
End Sub
Rem **********************************************************

Rem *** DEFINE TODAS AS OPCOES PARA JANELA DE RELATÓRIOS ***
Public Sub S_ToolsIimpression()
       ToolsIimpression.CRViewerRelatorios.EnableCloseButton = IniReportPropertiesCloseButton
       ToolsIimpression.CRViewerRelatorios.EnableExportButton = IniReportPropertiesExportButton
       ToolsIimpression.CRViewerRelatorios.EnableGroupTree = IniReportPropertiesGroupTree
       ToolsIimpression.CRViewerRelatorios.EnableNavigationControls = IniReportPropertiesNavigationControls
       ToolsIimpression.CRViewerRelatorios.EnablePrintButton = IniReportPropertiesPrintButton
       ToolsIimpression.CRViewerRelatorios.EnableProgressControl = IniReportPropertiesProgressControl
       ToolsIimpression.CRViewerRelatorios.EnableRefreshButton = IniReportPropertiesRefreshButton
       ToolsIimpression.CRViewerRelatorios.EnableSearchControl = IniReportPropertiesSearchControl
       ToolsIimpression.CRViewerRelatorios.EnableSearchExpertButton = IniReportPropertiesSearchExpertButton
       ToolsIimpression.CRViewerRelatorios.EnableSelectExpertButton = IniReportPropertiesSelectExpertButton
       ToolsIimpression.CRViewerRelatorios.EnableStopButton = IniReportPropertiesStopButton
       ToolsIimpression.CRViewerRelatorios.EnableZoomControl = IniReportPropertiesZoomControl
End Sub
Rem *********************************************************

Public Sub S_ToDivideInLine(aString As String, aSizeString As Integer)
       Dim SizeString As Integer
       Dim OneLine As String
       
       IniCheckComplement = " "
       
       If Trim(aString) = vbNullString Then Exit Sub
       If aSizeString = 0 Then Exit Sub
       
       Let pExtensiveLineOne = vbNullString
       Let pExtensiveLineTwo = vbNullString
       
       If Len(aString) > aSizeString Then
          Let OneLine = Left$(aString, aSizeString)
          Let pExtensiveLineOne = Left$(Left$(OneLine, InStrRev(OneLine, " ", True)) & String$(aSizeString, IniCheckComplement), aSizeString)
          Let pExtensiveLineTwo = Left$(Mid$(aString, InStrRev(Left$(aString, aSizeString), " ", True), Len(aString)) & String$(aSizeString, IniCheckComplement), aSizeString)
       Else
          Let pExtensiveLineOne = Left$(aString & String$(aSizeString, IniCheckComplement), aSizeString)
          Let pExtensiveLineTwo = String$(aSizeString, IniCheckComplement)
       End If
End Sub

Public Sub S_RegistraLogErros(ByVal lNumero As Long, ByVal sDescricao As String, ByVal sOrigem As String)

On Error Resume Next
       Dim fso As New FileSystemObject
       Dim Arquivo As File
       Dim arquivoLog As TextStream
       Dim mensagemDeErro As String
       Dim caminho As String
       Dim nomeArquivo As String
       
       caminho = App.Path + "\Log"
       nomeArquivo = "LOG_HBSLoc_" + CStr(Year(Date)) + F_Zero(CStr(Month(Date)), 2) + F_Zero(CStr(Day(Date)), 2) + ".LOG"
       
       If Not fso.FolderExists(caminho) Then
          fso.CreateFolder (caminho)
       End If
       
       If fso.FileExists(caminho + "\" + nomeArquivo) Then
          Set Arquivo = fso.GetFile(caminho + "\" + nomeArquivo)
       Else
          Set arquivoLog = fso.CreateTextFile(caminho + "\" + nomeArquivo)
              arquivoLog.Close
          Set Arquivo = fso.GetFile(caminho + "\" + nomeArquivo)
       End If

       'prepara o arquivo para anexa os dados
       Set arquivoLog = Arquivo.OpenAsTextStream(ForAppending)

       'monta informações para gerar a linha com erro
        mensagemDeErro = App.EXEName & _
                         " Versão: " & CStr(App.Major) & "." & CStr(App.Minor) & "." & CStr(App.Revision) & _
                         " " & _
                         " , Err. no: " & lNumero & _
                         " : " & _
                         sDescricao & _
                         " , Orig.: " & _
                         sOrigem & _
                         " , " & _
                         Now()

       'inclui linhas no arquivo texto
       arquivoLog.WriteLine mensagemDeErro

       'fecha e libera o objeto
       arquivoLog.Close
       Set arquivoLog = Nothing
       Set fso = Nothing
End Sub

Public Sub sRegistraLogErros(lNumero As Long, sDescricao As String, sOrigem As String)
       Dim fso As New FileSystemObject
       Dim Arquivo As File
       Dim arquivoLog As TextStream
       Dim mensagemDeErro As String
       Dim caminho As String
       Dim nomeArquivo As String

       caminho = App.Path + "\Log"
       nomeArquivo = "Log_" + CStr(Year(Date)) + F_Zero(CStr(Month(Date)), 2) + F_Zero(CStr(Day(Date)), 2) + ".LOG"

       If Not fso.FolderExists(caminho) Then
          fso.CreateFolder (caminho)
       End If

       If fso.FileExists(caminho + "\" + nomeArquivo) Then
          Set Arquivo = fso.GetFile(caminho + "\" + nomeArquivo)
       Else
          Set arquivoLog = fso.CreateTextFile(caminho + "\" + nomeArquivo)
              arquivoLog.Close
          Set Arquivo = fso.GetFile(caminho + "\" + nomeArquivo)
       End If

       'prepara o arquivo para anexa os dados
       Set arquivoLog = Arquivo.OpenAsTextStream(ForAppending)

       'monta informações para gerar a linha com erro
       If lNumero > 0 Then
          mensagemDeErro = App.EXEName + " -> " + _
                         " Versão: " + CStr(App.Major) + "." & CStr(App.Minor) + "." + CStr(App.Revision) + " - " + _
                         "Nro do Erro: " & CStr(lNumero) + ": " + _
                         sDescricao + _
                         ". Origem: " + sOrigem + _
                         ". (" + CStr(Now()) + ")"
        Else
          mensagemDeErro = App.EXEName + " -> " + _
                         " Versão: " + CStr(App.Major) + "." + CStr(App.Minor) + "." + CStr(App.Revision) + " - " + _
                         sDescricao + _
                         ". Origem: " + sOrigem + _
                         ". (" + CStr(Now()) + ")"

        End If

       'inclui linhas no arquivo texto
       arquivoLog.WriteLine mensagemDeErro

       'fecha e libera o objeto
       arquivoLog.Close
       Set arquivoLog = Nothing
       Set fso = Nothing
End Sub
Public Sub SetImpressoraLocalSistema(ByVal IMPRESSORA As String)
    Dim X      As Printer
    Dim Y      As String
    Y = UCase$(IMPRESSORA)
    For Each X In Printers
        If UCase$(X.DeviceName) = Y Then
            Set Printer = X
            Exit For
        End If
    Next X
End Sub


Public Sub SDadosEmpresa()
           Dim rstEmpresa As New ADODB.Recordset
           Dim cmdEmpresa As New ADODB.Command
           Set cmdEmpresa.ActiveConnection = CnnConexao
               cmdEmpresa.CommandText = "SP_ReturnCadastroEmpresas"
           Set rstEmpresa = cmdEmpresa.Execute(, EmpresaID, adCmdStoredProc)
           With rstEmpresa
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Let EmpresaNome = IIf(IsNull(!Nome), "NAO CADASTRADA", !Nome)
                   Let EmpresaFantasia = IIf(IsNull(!Fantasia), "NAO CADASTRADA", !Fantasia)
                   Let EmpresaCNPJ = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                   Let IEEmpresa = IIf(IsNull(!InscricaoEstadual), vbNullString, !InscricaoEstadual)
                   Let CidadeEmpresa = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                   Let EnderecoEmpresa = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                   Let NumeroEmpresa = IIf(IsNull(!numero), vbNullString, !numero)
                   Let BairroEmpresa = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                   Let EstadoEmpresa = IIf(IsNull(!Estado), vbNullString, !Estado)
                   Let CepEmpresa = IIf(IsNull(!cep), vbNullString, !cep)
                   
                Else
                   Let EmpresaNome = "EMPRESA NÃO ENCONTRADA"
                   Let EmpresaCNPJ = vbNullString
                   Let IEEmpresa = vbNullString
                   Let FoneEmpresa = vbNullString
                   Let CidadeEmpresa = vbNullString
                   Let EnderecoEmpresa = vbNullString
                   Let NumeroEmpresa = vbNullString
                   Let BairroEmpresa = vbNullString
                   Let EstadoEmpresa = vbNullString
                   Let CepEmpresa = vbNullString
                End If
                .Close
           End With
           Set rstEmpresa = Nothing
           Set cmdEmpresa = Nothing

End Sub

Public Sub MsgAcessoNegado()
       S_ErroBox "Acesso Negado...", _
                 "Verifique com o Administrador se tem acesso a esta tela ...", _
                 "Verificação de Acesso..."
End Sub

Rem *** SALVA CAMPO COM IMAGEM ***
Public Sub S_SalveImage(argFields As ADODB.Field, argFile As String)
        Dim b() As Byte
        Dim ff  As Long
        Dim n   As Long
        
        On Error GoTo ErrHandler
        ff = FreeFile
        Open argFile For Binary Access Read As ff
        n = LOF(ff)
        If n Then
           ReDim b(1 To n) As Byte
           Get ff, , b()
        End If
        Close ff
        argFields.Value = b()
        Exit Sub
    
ErrHandler:
    MsgBox "ERROR: " & Err.Description
End Sub
Rem ******************************

Rem *** RECUPERA CAMPO COM IMAGEM ***
Public Function F_RecoverImage(argField As ADODB.Field) As StdPicture
        Dim b()      As Byte
        Dim ff       As Long
        Dim File     As String
        Dim i        As Long
        Dim FileLen  As Long
        Dim Blocks   As Long
        Dim LeftOver As Long
    
        On Error GoTo ErrHandler
        File = "temppic.bmp"
        ff = FreeFile
        Open File For Binary Access Write As ff
        Blocks = Int(argField.ActualSize / nBUFFER)
        LeftOver = argField.ActualSize Mod nBUFFER
        b() = argField.GetChunk(LeftOver)
        Put ff, , b()
        For i = 1 To Blocks
            b() = argField.GetChunk(nBUFFER)
            Put ff, , b()
        Next
        Close ff
        Erase b
        Set F_RecoverImage = LoadPicture(File)
        Kill File
        Exit Function
    
ErrHandler:

End Function
Rem *********************************
