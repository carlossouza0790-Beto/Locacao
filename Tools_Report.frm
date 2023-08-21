VERSION 5.00
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{F4D98A18-8274-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mcpbarv2.ocx"
Begin VB.Form ToolsReport 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório"
   ClientHeight    =   8730
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   14100
   Icon            =   "Tools_Report.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8730
   ScaleWidth      =   14100
   Begin VB.Frame FrameReport 
      BackColor       =   &H00C0E0FF&
      Height          =   7815
      Index           =   0
      Left            =   -45
      TabIndex        =   0
      Top             =   960
      Width           =   14175
      Begin VB.Frame FrameDate 
         Caption         =   "Periodo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   1215
         Left            =   6120
         TabIndex        =   14
         Top             =   6120
         Visible         =   0   'False
         Width           =   4095
         Begin rdActiveDate.ActiveDate actDateBegin 
            Height          =   315
            Left            =   2400
            TabIndex        =   15
            Top             =   360
            Width           =   1455
            _ExtentX        =   2566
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
         Begin rdActiveDate.ActiveDate actDateEndBegin 
            Height          =   315
            Left            =   2400
            TabIndex        =   16
            Top             =   840
            Width           =   1455
            _ExtentX        =   2566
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
         Begin VB.Label LabelImpression 
            AutoSize        =   -1  'True
            Caption         =   "Informe a data Final:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   240
            Index           =   4
            Left            =   120
            TabIndex        =   18
            Top             =   840
            Width           =   2085
         End
         Begin VB.Label LabelImpression 
            AutoSize        =   -1  'True
            Caption         =   "Informe a data Inicial:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   240
            Index           =   3
            Left            =   120
            TabIndex        =   17
            Top             =   360
            Width           =   2205
         End
      End
      Begin VB.Frame FrameEquipamentosPorDeposito 
         Caption         =   "Emitir"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   6120
         TabIndex        =   10
         Top             =   6240
         Visible         =   0   'False
         Width           =   4575
         Begin VB.OptionButton OptionEmitir 
            Caption         =   "Disponiveis"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   2
            Left            =   3120
            TabIndex        =   13
            Top             =   360
            Width           =   1335
         End
         Begin VB.OptionButton OptionEmitir 
            Caption         =   "Locados"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   1
            Left            =   1680
            TabIndex        =   12
            Top             =   360
            Width           =   1095
         End
         Begin VB.OptionButton OptionEmitir 
            Caption         =   "Todos"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   0
            Left            =   240
            TabIndex        =   11
            Top             =   360
            Value           =   -1  'True
            Width           =   1095
         End
      End
      Begin VB.ComboBox ComboOrdem 
         Height          =   315
         Left            =   2160
         TabIndex        =   9
         Text            =   "Escolha aqui a ordem do seu Relatório"
         Top             =   6720
         Width           =   3705
      End
      Begin VB.ListBox ListReport 
         Height          =   5685
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   2
         Top             =   240
         Width           =   13935
      End
      Begin VB.CheckBox cheReport 
         Caption         =   "Selecionar todos "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Left            =   120
         TabIndex        =   1
         ToolTipText     =   "Permite selecionar todos as transportadoras automáticamente."
         Top             =   6120
         Width           =   4695
      End
      Begin SimpleCombo.Combo ComboOpcaoDeRelatorio 
         Height          =   315
         Left            =   2160
         TabIndex        =   3
         Top             =   6360
         Width           =   3705
         _ExtentX        =   6535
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
         Height          =   675
         Index           =   1
         Left            =   10920
         TabIndex        =   4
         ToolTipText     =   "Sistema de pesquisa avançada..."
         Top             =   6120
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1191
         Caption         =   "&Visualizar >>"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonReport 
         Height          =   675
         Index           =   0
         Left            =   12540
         TabIndex        =   5
         ToolTipText     =   "Sair do Sistema de Pesquisa..."
         Top             =   6120
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1191
         Caption         =   "&Sair..."
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin prjmcpbar.mcpbar mcpbarProgressReport 
         Height          =   255
         Left            =   120
         Top             =   7440
         Width           =   13935
         _ExtentX        =   24580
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
      Begin VB.Label labCliente 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ordenado por:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   0
         Left            =   630
         TabIndex        =   8
         Top             =   6720
         Width           =   1425
      End
      Begin VB.Label labCliente 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Opção de Relatório:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   4
         Left            =   120
         TabIndex        =   6
         Top             =   6360
         Width           =   1965
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   14100
      _ExtentX        =   24871
      _ExtentY        =   1614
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
      Picture         =   "Tools_Report.frx":0C9A
   End
End
Attribute VB_Name = "ToolsReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rstReport As New ADODB.Recordset
Dim SqlReport As String
Dim arrayOrder As Variant
Private myWhoTable As Variant
Private myWhoOrder As Variant
Private myWhoTitule As Variant
Private myWhoCheck As Variant
Private myWhoSql As Variant
Private myWhoFlag As Variant
Private myWhoID As Variant

Public Property Get PassVarWhoTable() As Variant
        PassVarWhoTable = myWhoTable
End Property

Public Property Let PassVarWhoTable(ByVal vNewValue As Variant)
         myWhoTable = vNewValue
End Property

Public Property Get PassVarWhoOrder() As Variant
        PassVarWhoOrder = myWhoOrder
End Property

Public Property Let PassVarWhoOrder(ByVal vNewValue As Variant)
         myWhoOrder = vNewValue
End Property

Public Property Get PassVarWhoTitule() As Variant
        PassVarWhoTitule = myWhoTitule
End Property

Public Property Let PassVarWhoTitule(ByVal vNewValue As Variant)
         myWhoTitule = vNewValue
End Property

Public Property Get PassVarWhoCheck() As Variant
        PassVarWhoCheck = myWhoCheck
End Property

Public Property Let PassVarWhoCheck(ByVal vNewValue As Variant)
         myWhoCheck = vNewValue
End Property

Public Property Get PassVarWhoSql() As Variant
        PassVarWhoSql = myWhoSql
End Property

Public Property Let PassVarWhoSql(ByVal vNewValue As Variant)
         myWhoSql = vNewValue
End Property

Public Property Get PassVarWhoFlag() As Variant
        PassVarWhoFlag = myWhoFlag
End Property

Public Property Let PassVarWhoFlag(ByVal vNewValue As Variant)
         myWhoFlag = vNewValue
End Property

Public Property Get PassVarWhoID() As Variant
        PassVarWhoID = myWhoID
End Property

Public Property Let PassVarWhoID(ByVal vNewValue As Variant)
         myWhoID = vNewValue
End Property

Private Sub SToStart()
        Dim CountSelecionado As Integer
        Dim Formula As String
        Dim StrutureReport As String
        
        If ComboOpcaoDeRelatorio.id = 0 Then
           S_ErroBox "Nenhum relatório tipo de relatório foi escolhido", _
                     "Escolha um relatório.", _
                     "Validação de Relatório"
           Exit Sub
        End If
        
        If Right$(IniPathStructureReport, 1) <> "\" Then
           IniPathStructureReport = IniPathStructureReport & "\"
        End If
        Let StrutureReport = IniPathStructureReport & ComboOpcaoDeRelatorio.Column(2) & ".rpt"
        
        S_Message "Selecionado Filtro..."
                  If Not myWhoFlag Then
                     'Let Formula = "{" & ComboOpcaoDeRelatorio.Column(3) & ".ID_Empresa}=" & EmpresaID & " and "
                  End If
                  Let Formula = Formula & " not {" & ComboOpcaoDeRelatorio.Column(3) & ".FlagExclusao} and ("
                  With ListReport
                       If cheReport.Value = 0 And ListReport.ListCount > 0 Then
                          mcpbarProgressReport.Max = .ListCount - 1
                          mcpbarProgressReport.Visible = True
                          For CountSelecionado = 0 To .ListCount - 1
                              If .Selected(CountSelecionado) Then
                                 Let Formula = Formula & "{" & ComboOpcaoDeRelatorio.Column(3) & "." & myWhoID & "}=" & .ItemData(CountSelecionado) & " or "
                              End If
                              mcpbarProgressReport.Value = CountSelecionado
                          Next
                          mcpbarProgressReport.Visible = False
                       End If
                  End With
                  If Trim(Formula) <> vbNullString Then
                     If Right(Formula, 4) = " or " Then Let Formula = Left$(Formula, Len(Formula) - 4) & ")"
                     If Right(Formula, 6) = " and (" Then Let Formula = Left$(Formula, Len(Formula) - 6)
                  End If
                  If ComboOpcaoDeRelatorio.Text = "Listagem de Equipamentos por Deposito" Then
                       If OptionEmitir(1).Value Then Formula = Formula & " and {Vendas_CadastroProdutosPatrimonio.ID_Pedido} > 0 "
                       If OptionEmitir(2).Value Then Formula = Formula & " and {Vendas_CadastroProdutosPatrimonio.ID_Pedido} = 0 "
                  End If
                  If ComboOpcaoDeRelatorio.Text = "Listagem de Clientes por Data de Cadastro" Then
                       Formula = Formula & " and  {Cadastro_Clientes.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                             CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text))
                       
                      IniReportParameterObservation = "Clientes Cadastrados de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                  End If
                  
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
                    If Trim(Formula) <> vbNullString And ComboOpcaoDeRelatorio.Text <> "Listagem de Clientes por Data de Cadastro" Then
                       pCrystalReport.RecordSelectionFormula = Formula
                    End If
                    If Trim(ComboOrdem.Text) <> vbNullString And ComboOrdem.Text <> "Escolha aqui a ordem do seu relatório..." Then
                       Set pCrystalDatabaseField = pCrystalReport.Database.Tables.Item(ComboOpcaoDeRelatorio.Column(5)).Fields.GetItemByName(ComboOrdem.Text)
                       pCrystalReport.RecordSortFields.Add pCrystalDatabaseField, crAscendingOrder
                    End If
                    
        S_Message "Disparando o Relatório"
                    With pCrystalReport
                         .FormulaFields.GetItemByName("ParameterObservation").Text = "'" & IniReportParameterObservation & "'"
                         .FormulaFields.GetItemByName("ParameterMarketing").Text = "'" & IniReportParameterMarketing & "'"
                         .FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", vbNullString)
                         If ComboOpcaoDeRelatorio.Text = "Listagem de Clientes por Data de Cadastro" Then
                             pCrystalReport.ParameterFields.Item(1).AddCurrentValue (actDateBegin.Text)
                             pCrystalReport.ParameterFields.Item(2).AddCurrentValue (actDateEndBegin.Text)
                         End If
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

Private Sub SToExit()
        Unload Me
End Sub

Private Sub ComboOpcaoDeRelatorio_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           ComboOrdem.SetFocus
        End If
End Sub

Private Sub ComboOpcaoDeRelatorio_LostFocus()
        If ComboOpcaoDeRelatorio.Text = "Listagem de Equipamentos por Deposito" Then
            FrameEquipamentosPorDeposito.Visible = True
            
        Else
            FrameEquipamentosPorDeposito.Visible = False
        End If
        If ComboOpcaoDeRelatorio.Text = "Listagem de Clientes por Data de Cadastro" Then
            FrameDate.Visible = True
        Else
            FrameDate.Visible = False
        End If
         
End Sub

Private Sub ComboOrdem_GotFocus()
        With ComboOrdem
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ComboOrdem_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           mcroundbuttonReport(1).SetFocus
        End If
End Sub

Private Sub ComboOrdem_LostFocus()
        ComboOrdem.BackColor = IniColorLostFocus
End Sub

Private Sub Form_Load()
        On Error GoTo GoF_ResearchTables
        
        S_Message "Acionando Janela de Relatórios..."
                  Let VersaoWin = "V1.0.0.1 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Relatórios", "Relatórios e Listagens.", False, False
                  Show
                  Me.Top = 50
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("SystemTabelaCbo_TipoDeRelatorio") Then GoTo GoF_ResearchTables
        
        S_Message "Carregando Tipos de Relatório..."
                  Dim rstComboOpcaoDeRelatorio As New ADODB.Recordset
                  Dim CmdComboOpcaoDeRelatorio As New ADODB.Command
                  Dim SqlViewrstComboOpcaoDeRelatorio As String
                  
                  Set CmdComboOpcaoDeRelatorio.ActiveConnection = CnnConexao
                      CmdComboOpcaoDeRelatorio.CommandText = "SPSystem_ReturnOpcoesDeRelatorios"
                  Set rstComboOpcaoDeRelatorio = CmdComboOpcaoDeRelatorio.Execute(, Array(myWhoTable, EmpresaID), adCmdStoredProc)
                  With rstComboOpcaoDeRelatorio
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                           ComboOpcaoDeRelatorio.DataArray = .GetRows(.RecordCount)
                           ComboOpcaoDeRelatorio.id = 1
                       End If
                       .Close
                       Set rstComboOpcaoDeRelatorio = Nothing
                       Set CmdComboOpcaoDeRelatorio = Nothing
                  End With
        
        S_Message "Carregando..."
                  Dim rstListReport As New ADODB.Recordset
                  Dim CmdListReport As New ADODB.Command
                  Dim SqlViewReport As String
                  Dim CountProgressBar As Long
                  
                  If myWhoFlag Then
                     Let SqlViewReport = myWhoSql
                     Set rstListReport = CreateObject("ADODB.RecordSet")
                     Set rstListReport.ActiveConnection = CnnConexao
                     rstListReport.Open SqlViewReport, , adOpenForwardOnly, adLockReadOnly
                  Else
                     Set CmdListReport.ActiveConnection = CnnConexao
                         CmdListReport.CommandText = myWhoSql
                     Set rstListReport = CmdListReport.Execute(, Array(EmpresaID), adCmdStoredProc)
                  End If
                  With rstListReport
                       If .RecordCount > 0 Then .MoveFirst
                       mcpbarProgressReport.Max = .RecordCount
                       mcpbarProgressReport.Min = 1
                       mcpbarProgressReport.Visible = True

                       Do While Not .EOF
                                ListReport.AddItem IIf(IsNull(.Fields(1)), vbNullString, .Fields(1))
                                ListReport.ItemData(ListReport.NewIndex) = .Fields(0)
                                
                                CountProgressBar = CountProgressBar + 1
                                mcpbarProgressReport.Value = CountProgressBar
                                .MoveNext
                       Loop
                       mcpbarProgressReport.Visible = False
                       .Close
                       Set rstListReport = Nothing
                       Set CmdListReport = Nothing
                  End With
                  ListReport.SetFocus
        
        S_Message "Carregando Ordens..."
                  arrayOrder = Split(myWhoOrder, "|")
                  
                  Dim CountForOrder As Integer
                  With ComboOrdem
                       .Clear
                       For CountForOrder = 0 To UBound(arrayOrder)
                           .AddItem arrayOrder(CountForOrder)
                       Next
                  End With
                  ComboOpcaoDeRelatorio.Text = "Escolha aqui o tipo de relatório..."
                  ComboOrdem.Text = "Escolha aqui a ordem do seu relatório..."
                  cheReport.Caption = myWhoCheck
                  actDateBegin.Text = "01" & Right(Date, 8)
                  actDateEndBegin.Text = Date
                  
        S_EndOFMessage
        Exit Sub

GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub ListReport_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboOpcaoDeRelatorio.SetFocus
End Sub

Private Sub mcroundbuttonReport_Click(Index As Integer)
        Select Case Index
               Case 0: SToExit
               Case 1: SToStart
        End Select
End Sub
