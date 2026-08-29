VERSION 5.00
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{F4D98A18-8274-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mcpbarv2.ocx"
Begin VB.Form VendasOrcamentoRelatorio 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório de Orçamentos"
   ClientHeight    =   5370
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8400
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5370
   ScaleWidth      =   8400
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameReport 
      BackColor       =   &H00C0E0FF&
      Height          =   4335
      Index           =   0
      Left            =   75
      TabIndex        =   9
      Top             =   960
      Width           =   8295
      Begin SimpleCombo.Combo ComboSituacao 
         Height          =   315
         Left            =   5520
         TabIndex        =   2
         ToolTipText     =   "Escolha aqui a situação do orçamento que deseja imprimir!"
         Top             =   840
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   556
         AutoDropDown    =   -1  'True
         Text            =   "Escolha aqui a situação!"
         BeginProperty ComboFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ListComboWidth  =   0
      End
      Begin rdActiveDate.ActiveDate ActiveDateEndBegin 
         Height          =   315
         Left            =   6840
         TabIndex        =   1
         Top             =   480
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   556
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FontName        =   "MS Sans Serif"
         FontSize        =   8,25
      End
      Begin rdActiveDate.ActiveDate ActiveDateBegin 
         Height          =   315
         Left            =   5520
         TabIndex        =   0
         Top             =   480
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FontName        =   "MS Sans Serif"
         FontSize        =   8,25
      End
      Begin VB.CheckBox cheReport 
         Caption         =   "Selecionar todos os Orçamentos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   7
         Top             =   3240
         Width           =   4695
      End
      Begin VB.ListBox ListReport 
         Height          =   2985
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   6
         Top             =   240
         Width           =   5295
      End
      Begin SimpleCombo.Combo ComboTipoDeRelatorio 
         Height          =   315
         Left            =   75
         TabIndex        =   8
         Top             =   3840
         Width           =   4905
         _ExtentX        =   8652
         _ExtentY        =   556
         AutoDropDown    =   0   'False
         BeginProperty ComboFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ListComboWidth  =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonReport 
         Height          =   555
         Index           =   1
         Left            =   5520
         TabIndex        =   4
         ToolTipText     =   "Sistema de pesquisa avançada..."
         Top             =   1800
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   979
         Caption         =   "&Visualizar >>"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BackColor       =   14215660
         RoundSize       =   30
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonReport 
         Height          =   555
         Index           =   0
         Left            =   6900
         TabIndex        =   5
         ToolTipText     =   "Sair do Sistema de Pesquisa..."
         Top             =   1800
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   979
         Caption         =   "&Sair..."
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BackColor       =   14215660
         RoundSize       =   30
      End
      Begin prjmcpbar.mcpbar mcpbarProgressReport 
         Height          =   255
         Left            =   5520
         Top             =   2400
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   450
         BarColor2       =   16777152
         Caption         =   "Carregando..."
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Value           =   1
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonReport 
         Height          =   555
         Index           =   2
         Left            =   5580
         TabIndex        =   3
         ToolTipText     =   "Sair do Sistema de Pesquisa..."
         Top             =   1200
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   979
         Caption         =   "Carregar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BackColor       =   14215660
         RoundSize       =   30
      End
      Begin VB.Label labCliente 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data Inicial      e  Data Final"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   0
         Left            =   5520
         TabIndex        =   12
         Top             =   240
         Width           =   2385
      End
      Begin VB.Label labCliente 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Opção de Relatório:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   4
         Left            =   75
         TabIndex        =   10
         Top             =   3600
         Width           =   1815
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerToolsReport 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   8400
      _ExtentX        =   14817
      _ExtentY        =   2064
      BackColor       =   14737632
      BorderStyle     =   1
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontDescription {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColorDescription=   4210752
      Picture         =   "Vendas_OrcamentoRelatorio.frx":0000
   End
End
Attribute VB_Name = "VendasOrcamentoRelatorio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim VersaoWin As String
Dim NomeDaRepresentante As String

Private Sub SCombo()
        S_Message "Carregando Tipos de Relatório..."
                  Dim rstComboSituacaoDoOrcamento As New ADODB.Recordset
                  Dim CmdComboSituacaoDoOrcamento As New ADODB.Command
                  
                  Set CmdComboSituacaoDoOrcamento.ActiveConnection = CnnConexao
                      CmdComboSituacaoDoOrcamento.CommandText = "SPVendas_ReturnTabelaSituacaoOrcamento"
                  Set rstComboSituacaoDoOrcamento = CmdComboSituacaoDoOrcamento.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstComboSituacaoDoOrcamento
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                           ComboSituacao.DataArray = .GetRows(.RecordCount)
                           ComboSituacao.ID = 1
                       End If
                       .Close
                       Set rstComboSituacaoDoOrcamento = Nothing
                       Set CmdComboSituacaoDoOrcamento = Nothing
                  End With
        
        S_Message "Carregando Tipos de Relatório..."
                  Dim rstComboTipoDeRelatorio As New ADODB.Recordset
                  Dim CmdComboTipoDeRelatorio As New ADODB.Command
                  Dim SqlViewrstComboTipoDeRelatorio As String
                  
                  Set CmdComboTipoDeRelatorio.ActiveConnection = CnnConexao
                      CmdComboTipoDeRelatorio.CommandText = "SPSystem_ReturnOpcoesDeRelatorios"
                  Set rstComboTipoDeRelatorio = CmdComboTipoDeRelatorio.Execute(, Array(EmpresaID, Me.Name), adCmdStoredProc)
                  With rstComboTipoDeRelatorio
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                           ComboTipoDeRelatorio.DataArray = .GetRows(.RecordCount)
                           ComboTipoDeRelatorio.ID = 1
                       End If
                       .Close
                       Set rstComboTipoDeRelatorio = Nothing
                       Set CmdComboTipoDeRelatorio = Nothing
                  End With
End Sub

Private Function FReport(argString As String)
        Dim Flag As Boolean
        Let Flag = True
        
        Select Case argString
               Case "DataInicial"
                    With ActiveDateBegin
                         If Trim(.Text) = vbNullString Then
                            S_ErroBox "Não foi informado a data inicial.", _
                                      "É necessário informar uma datas inicial.", _
                                      "Validação de Orçamento."
                            Flag = False
                         ElseIf Trim(ActiveDateEndBegin.Text) <> vbNullString And Trim(.Text) = vbNullString Then
                                S_ErroBox "Foi informado a data final mas não foi informado a data inicial.", _
                                          "Informe as duas datas.  Deixa as duas vazias para todos orçamentos.", _
                                          "Validação de Orçamento."
                                Flag = False
                         End If
                    End With
               Case "DataFinal"
                    With ActiveDateEndBegin
                         If Trim(.Text) = vbNullString Then
                            S_ErroBox "Não foi informado a data final.", _
                                      "Informe uma data final.", _
                                      "Validação de Orçamento."
                            Flag = False
                         ElseIf Trim(ActiveDateBegin.Text) <> vbNullString And Trim(.Text) = vbNullString Then
                                S_ErroBox "Foi informado a data inicial mas não foi informado a data final.", _
                                          "Informe as duas datas.  Deixa as duas vazias para todos orçamentos.", _
                                          "Validação de Orçamento."
                                Flag = False
                         ElseIf CDate(ActiveDateBegin.Text) > CDate(.Text) Then
                                S_ErroBox "A Data inicial é maior que a data final.", _
                                          "Verifique e troque a data inicial para uma menor.", _
                                          "Validação de Orçamento."
                                Flag = False
                         End If
                    End With
        End Select
        
        If Not Flag Then
           Select Case argString
                  Case "DataInicial": ActiveDateBegin.SetFocus
                  Case "DataFinal": ActiveDateEndBegin.SetFocus
           End Select
        End If
        
        FReport = Flag
End Function

Private Sub SToLoad()
        S_Message "Consistindo validações "
                If Not FReport("DataInicial") Then GoTo GoSToLoad
                If Not FReport("DataFinal") Then GoTo GoSToLoad
                
        S_Message "Carregando Orçamentos..."
                  Dim rstOrcamentos As New ADODB.Recordset
                  Dim cmdOrcamentos As New ADODB.Command
                  Dim CountProgressBar As Long
                  
                  Set cmdOrcamentos.ActiveConnection = CnnConexao
                      cmdOrcamentos.CommandText = "SPVendas_ReturnOrcamento"
                  Set rstOrcamentos = cmdOrcamentos.Execute(, Array(EmpresaID, ActiveDateBegin.Text, ActiveDateEndBegin.Text), adCmdStoredProc)
                  With rstOrcamentos
                       If .RecordCount > 0 Then .MoveFirst
                       mcpbarProgressReport.Max = .RecordCount
                       mcpbarProgressReport.Min = 1
                       mcpbarProgressReport.Visible = True

                       Do While Not .EOF
                                ListReport.AddItem F_Zero(CStr(!ID_Orcamento), 5) & "-" & IIf(IsNull(!Nome), vbNullString, !Nome)
                                ListReport.ItemData(ListReport.NewIndex) = !ID_Orcamento
                                
                                CountProgressBar = CountProgressBar + 1
                                mcpbarProgressReport.Value = CountProgressBar
                                .MoveNext
                       Loop
                       mcpbarProgressReport.Visible = False
                       .Close
                       Set rstOrcamentos = Nothing
                       Set cmdOrcamentos = Nothing
                  End With
                  ListReport.SetFocus
        S_EndOFMessage
        Exit Sub
        
GoSToLoad:
End Sub

Private Sub SToStart()
        Dim CountSelecionado As Integer
        Dim Formula As String
        Dim StrutureReport As String
        
        If ComboTipoDeRelatorio.ID = 0 Then
           S_ErroBox "Nenhum relatório tipo de relatório foi escolhido", _
                     "Escolha um relatório.", _
                     "Validação de Relatório"
           Exit Sub
        End If
        
        Let StrutureReport = IniPathStructureReport & "\" & ComboTipoDeRelatorio.Column(2) & ".rpt"
        
        S_Message "Selecionado Filtro..."
                  Let Formula = " not {" & ComboTipoDeRelatorio.Column(3) & ".FlagExclusao} and ("
                  With ListReport
                       If cheReport.Value = 0 And ListReport.ListCount > 0 Then
                          mcpbarProgressReport.Max = .ListCount - 1
                          mcpbarProgressReport.Visible = True
                          For CountSelecionado = 0 To .ListCount - 1
                              If .Selected(CountSelecionado) Then
                                 Let Formula = Formula & "{" & ComboTipoDeRelatorio.Column(3) & ".ID_Representante}=" & .ItemData(CountSelecionado) & " or "
                              End If
                              mcpbarProgressReport.Value = CountSelecionado
                          Next
                          mcpbarProgressReport.Visible = False
                       End If
                  End With
                  If Trim(Formula) <> vbNullString Then
                     If InStrRev(Formula, " or ") > 0 Then
                        Let Formula = Left(Formula, InStrRev(Formula, " or ") - IIf(InStrRev(Formula, " or ") > 0, 1, 0))
                     End If
                     If InStrRev(Formula, " and ") > 0 Then
                        Let Formula = Left(Formula, InStrRev(Formula, " and ") - IIf(InStrRev(Formula, " and ") > 0, 1, 0))
                     End If
                  End If
                  Let Formula = Trim(Trim(Formula) & IIf(InStr(1, Formula, " and ") > 0, ")", vbNullString))
                  
        S_Message "Verifica o path..."
                  If Dir(StrutureReport) = vbNullString Then
                     S_ErroBox "Estrutura do Relatório solicitado não foi encontrado (" & StrutureReport & ")", _
                               "Verifique na ->Configuração do sistema -> Aba Caminho, se esta indicado a Pasta correta.", _
                               "Falha no Relatório."
                     GoTo GoSSTart
                  End If

        S_Message "Carregando View do Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(StrutureReport)
                    Set pCrystalDatabase = pCrystalReport.Database
                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables

        S_Message "Parametros redefinidos pelo sistema..."
                    S_ImpPreview

        S_Message "Verificando localização da base de dados..."
                    For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next
                    If ComboTipoDeRelatorio.Column(4) > 0 Then
                       Dim rstSubReports As New ADODB.Recordset
                       Dim cmdSubReports As New ADODB.Command

                       Set cmdSubReports.ActiveConnection = CnnConexao
                           cmdSubReports.CommandText = "SPSystem_ReturnOpcoesDeSubRelatorios"
                       Set rstSubReports = cmdSubReports.Execute(, Array(ComboTipoDeRelatorio.Column(4)), adCmdStoredProc)
                       With rstSubReports
                            If .RecordCount > 0 Then
                               Set pCrystalSubReport = pCrystalReport.OpenSubreport(!NameReport)
                               For Each pCrystalDatabaseTable In pCrystalSubReport.Database.Tables
                                   pCrystalDatabaseTable.Location = IniPathDataBase
                               Next
                           End If
                       End With
                       Set rstSubReports = Nothing
                       Set cmdSubReports = Nothing
                    End If
                    
                    If Trim(Formula) <> vbNullString Then
                       pCrystalReport.RecordSelectionFormula = Formula
                    End If
                    
        S_Message "Disparando o Relatório"
                    With pCrystalReport
                              .FormulaFields.GetItemByName("ParameterObservation").Text = "'" & IniReportParameterObservation & "'"
                              .FormulaFields.GetItemByName("ParameterMarketing").Text = "'" & IniReportParameterMarketing & "'"
                              .FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", vbNullString)
                    End With
                        
                    With ToolsIimpression
                           .CRViewerRelatorios.ReportSource = pCrystalReport
                           .Caption = Me.Caption
                           .CRViewerRelatorios.ViewReport
                           .ZOrder
                    End With
                        
GoSSTart:
        S_EndOFMessage
End Sub

Private Function FRepresentanteSearh(argCode As Integer) As Boolean
        Dim Cmd As New ADODB.Command
        Dim rstCodeRepresentante As New ADODB.Recordset
           
        Set Cmd.ActiveConnection = CnnConexao
        Cmd.CommandText = "SPReturn_CadastroRepresentantesCode"
        Set rstCodeRepresentante = Cmd.Execute(, Array(argCode), adCmdStoredProc)
        
        With rstCodeRepresentante
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                NomeDaRepresentante = IIf(IsNull(!Nome), vbNullString, !Nome)
                FRepresentanteSearh = True
             Else
                S_ErroBox "Código de Representante não encontrado.", _
                          "Não existe nenhuma Representante com o código informada, verifique e informe novamente.", _
                          "Validação de Busca..."
                NomeDaRepresentante = vbNullString
                FRepresentanteSearh = False
             End If
        End With
        
        rstCodeRepresentante.Close
        Set rstCodeRepresentante = Nothing
End Function

Private Sub SToReport()

End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub ActiveDateBegin_GotFocus()
        With ActiveDateBegin
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActiveDateBegin_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FReport("Data Inicial") Then ActiveDateEndBegin.SetFocus
        End If
End Sub

Private Sub ActiveDateBegin_LostFocus()
        ActiveDateBegin.BackColor = IniColorLostFocus
End Sub

Private Sub ActiveDateEndBegin_GotFocus()
        With ActiveDateEndBegin
            .SelLength = Len(.Text)
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActiveDateEndBegin_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FReport("DataFinal") Then mcroundbuttonReport(2).SetFocus
        End If
End Sub

Private Sub ActiveDateEndBegin_LostFocus()
        ActiveDateEndBegin.BackColor = IniColorLostFocus
End Sub

Private Sub cheReport_Click()
        cheReport.FontBold = cheReport.Value
        
        Dim CountForListReport As Integer
        With ListReport
             mcpbarProgressReport.Min = 1
             mcpbarProgressReport.Max = .ListCount - 1
             mcpbarProgressReport.Visible = True
             For CountForListReport = 0 To .ListCount - 1
                 .Selected(CountForListReport) = cheReport.Value
             Next
             mcpbarProgressReport.Visible = False
        End With
End Sub

Private Sub ComboTipoDeRelatorio_GotFocus()
         ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub ComboTipoDeRelatorio_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            mcroundbuttonReport(1).SetFocus
        End If
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: SToReport
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoForm_Load
        End If
        
        S_Message "Acionando Janela de Representantes..."
                  Let VersaoWin = "V1.0.0.1 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Relatório de Orçamentos.", "Orçamento, Produção, envio por e-Mail.", False, False
                  mcpbarProgressReport.BackColor = RGB(192, 223, 239)
                  Show
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_Orcamentos") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Vendas_OrcamentosItens") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Vendas_TabelaSituacaoOrcamento") Then GoTo GoF_ResearchTables
        SCombo
        
        ActiveDateBegin.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
        ActiveDateEndBegin.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
        
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            Exit Sub
            
errGoForm_Load:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListReport_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           mcroundbuttonReport(1).SetFocus
        End If
End Sub

Private Sub mcroundbuttonReport_Click(Index As Integer)
        Select Case Index
               Case 0: SToExit
               Case 1: SToStart
               Case 2: SToLoad
        End Select
End Sub


