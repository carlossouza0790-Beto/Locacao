VERSION 5.00
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form EventosRelatorios 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatorios"
   ClientHeight    =   8445
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   14580
   ForeColor       =   &H00000938&
   Icon            =   "Eventos_Relatorios.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8445
   ScaleWidth      =   14580
   Begin VB.Frame FrameOrcamentos 
      Caption         =   "Emitir por Status :"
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
      Height          =   735
      Left            =   5640
      TabIndex        =   25
      Top             =   7320
      Visible         =   0   'False
      Width           =   3135
      Begin VB.ComboBox comStatus 
         Height          =   315
         Left            =   120
         TabIndex        =   26
         Top             =   240
         Width           =   2775
      End
   End
   Begin VB.Frame FrameSaldoInicial 
      Caption         =   "Saldo Inicial do Fluxo de Caixa"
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
      Height          =   735
      Left            =   5640
      TabIndex        =   23
      Top             =   6840
      Visible         =   0   'False
      Width           =   3375
      Begin VB.TextBox TxtSaldoInicial 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   120
         MaxLength       =   12
         TabIndex        =   24
         ToolTipText     =   "Saldo Inicial do Fluxo de Caixa"
         Top             =   240
         Width           =   2415
      End
   End
   Begin VB.Frame FrameQuantidade 
      Caption         =   "Quantidade de Etiquetas"
      ForeColor       =   &H00800000&
      Height          =   735
      Left            =   5640
      TabIndex        =   21
      Top             =   6840
      Visible         =   0   'False
      Width           =   3135
      Begin VB.TextBox TxtQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   405
         Left            =   240
         MaxLength       =   5
         TabIndex        =   22
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Frame Frame2 
      Height          =   4695
      Left            =   5520
      TabIndex        =   15
      Top             =   840
      Width           =   8895
      Begin VB.TextBox txtBusca 
         Appearance      =   0  'Flat
         Height          =   315
         Index           =   0
         Left            =   0
         MaxLength       =   50
         TabIndex        =   18
         Top             =   4275
         Width           =   8775
      End
      Begin VB.ListBox ListEscolher 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Height          =   3735
         Index           =   0
         Left            =   0
         OLEDropMode     =   1  'Manual
         Sorted          =   -1  'True
         TabIndex        =   17
         Top             =   480
         Width           =   4800
      End
      Begin VB.ListBox ListSelecionado 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Height          =   3735
         Index           =   0
         Left            =   4845
         OLEDropMode     =   1  'Manual
         Sorted          =   -1  'True
         TabIndex        =   16
         Top             =   480
         Width           =   4020
      End
      Begin VB.Label LabelEscolher 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Á Escolher:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   0
         Left            =   60
         TabIndex        =   20
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label LabelSelecionado 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Selecionados:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   0
         Left            =   4860
         TabIndex        =   19
         Top             =   240
         Width           =   1515
      End
   End
   Begin VB.Frame FrameVctoOuEmissao 
      Caption         =   "Emitir Relatorio por :"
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
      Height          =   735
      Left            =   5640
      TabIndex        =   9
      Top             =   6240
      Visible         =   0   'False
      Width           =   3135
      Begin VB.ComboBox ComEmitirPor 
         Height          =   315
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   2775
      End
   End
   Begin VB.Frame FrameOrderBy 
      Caption         =   "Qual campo deseja a Ordem ?"
      ForeColor       =   &H00800000&
      Height          =   735
      Left            =   5640
      TabIndex        =   7
      Top             =   6480
      Width           =   3135
      Begin VB.ComboBox ComOrdem 
         Height          =   315
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   2775
      End
   End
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
      Height          =   1455
      Left            =   9360
      TabIndex        =   2
      Top             =   6600
      Width           =   5055
      Begin rdActiveDate.ActiveDate actDateBegin 
         Height          =   315
         Left            =   2400
         TabIndex        =   3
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
         TabIndex        =   4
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
         TabIndex        =   6
         Top             =   360
         Width           =   2205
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
         TabIndex        =   5
         Top             =   840
         Width           =   2085
      End
   End
   Begin VB.Frame FrameModeList 
      Caption         =   "Qual forma de relatórios deseja ?"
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
      Height          =   735
      Left            =   5640
      TabIndex        =   0
      Top             =   5640
      Visible         =   0   'False
      Width           =   3135
      Begin VB.ComboBox ComForma 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   315
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   2775
      End
   End
   Begin MSComctlLib.ImageList imageReport 
      Left            =   120
      Top             =   1680
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Eventos_Relatorios.frx":1CCA
            Key             =   "iRelatorio"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Eventos_Relatorios.frx":1FE6
            Key             =   "iListagem"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.TreeView TreeViewReport 
      Height          =   7455
      Left            =   0
      TabIndex        =   11
      Top             =   960
      Width           =   5415
      _ExtentX        =   9551
      _ExtentY        =   13150
      _Version        =   393217
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   6
      FullRowSelect   =   -1  'True
      HotTracking     =   -1  'True
      SingleSel       =   -1  'True
      BorderStyle     =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonReport 
      Height          =   855
      Index           =   0
      Left            =   120
      TabIndex        =   12
      ToolTipText     =   "Imprimir"
      Top             =   1080
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   1508
      Caption         =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Eventos_Relatorios.frx":2302
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonSair 
      Height          =   735
      Left            =   10320
      TabIndex        =   13
      ToolTipText     =   "Sair do Modulo Relatorios"
      Top             =   5640
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   1296
      Caption         =   "Sair"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Eventos_Relatorios.frx":24FF
      BackColor       =   14215660
      ForeColor       =   8421504
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonReport 
      Height          =   735
      Index           =   1
      Left            =   12240
      TabIndex        =   14
      ToolTipText     =   "Gerar Relatório"
      Top             =   5640
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   1296
      Caption         =   "Iniciar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Eventos_Relatorios.frx":26F6
      BackColor       =   14215660
      ForeColor       =   8421504
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonTitulo 
      Height          =   855
      Left            =   0
      TabIndex        =   27
      Top             =   0
      Width           =   14535
      _ExtentX        =   25638
      _ExtentY        =   1508
      Caption         =   ""
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Black"
         Size            =   21.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   14215660
      ForeColor       =   15202555
   End
   Begin VB.Label LabelTitulo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   495
      Left            =   0
      TabIndex        =   28
      Top             =   0
      Width           =   14295
   End
End
Attribute VB_Name = "EventosRelatorios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Dim rstReport As New ADODB.Recordset
Dim rstTempRelatorio As New ADODB.Recordset
Dim cmdRecebidas As New ADODB.Command
Dim rstRecebidas As New ADODB.Recordset
Dim rstRecebidasParcial As New ADODB.Recordset
Dim rstReceitasAbertas As New ADODB.Recordset
Dim cmdReceitasAbertas As New ADODB.Command
Dim cmdRecebidasParcial As New ADODB.Command
Dim CatalogTables As New ADOX.Catalog
Dim Nos As Node
Dim nodx As Node
Dim ReportStart As String
Dim CrystalStructure As String
Dim FlagNavegarEntreLists As Boolean
Dim FlagNavegarEntreBusca As Boolean
Dim cmdReceitas As New ADODB.Command
Dim cmdDespesas As New ADODB.Command
Dim rstReceitas  As New ADODB.Recordset
Dim rstDespesas  As New ADODB.Recordset
Dim TableInToReport As String
Dim Formula As String
Dim AxObservacao As String

'Contadores
Dim CountSelecionado As Integer
Dim CountTotal As Integer
Dim CountList As Integer
Dim CountListItem As Integer

'Definição de Ordem para Crystal
Dim crxDataBaseField As CRAXDRT.DatabaseFieldDefinition

'Controles de filtros
Dim FormaDoReport As String
Dim FlagOrderByReport As Boolean
Dim FlagDateReport As Boolean
Dim FlagWheelFoot As Boolean
Dim KeyEstrangeira() As String

Dim SqlFluxoDespesas As String
Dim axSaldoInicial As Double
Dim rstFluxoReceitas  As New ADODB.Recordset
Dim cmdFluxoReceitas  As New ADODB.Command
Dim rstFluxoDespesas  As New ADODB.Recordset

Dim cmdFluxoDespesas  As New ADODB.Command
Dim cmdComissoes As New ADODB.Command
Dim cmdContratosEmitidos As New ADODB.Command
Dim rstContratosEmitidos As New ADODB.Recordset
Dim rstComissoes As New ADODB.Recordset
Dim cmdCurvaABC As New ADODB.Command
Dim rstCurvaABC As New ADODB.Recordset
Dim rstFluxoDeCaixa  As New ADODB.Recordset
Dim PrimeiroLcto As Boolean
Dim axSaldoAcumulado As Double
Dim axSaldoInicialLcto As Double
Dim IDBalanco As Long
Dim CalcularComissaoDataPagamento As Boolean
Dim Nome As String
Dim DiasContrato As String
Dim DataVencimentoLocacao As String
Dim Contrato, axNumeroFatura, AxObra As String

Private Sub SCombos()
           'configuração das combos
            With ComForma
                   .Clear
                   .AddItem "Analitico"
                   .AddItem "Sintetico"
                   .Text = "Sintetico"
            End With
            
            With ComEmitirPor
                  .Clear
                  .AddItem "Emissão"
                  .AddItem "Vencimento"
                  .Text = "Vencimento"
             End With
             
             With comStatus
                    .Clear
                   .AddItem "Aprovado"
                   .AddItem "Aberto"
                   .AddItem "Ambos"
                   .Text = "Aprovado"
             End With
End Sub
Private Sub CarregaComboEmitirPor(ArgTipo As String)
     Select Case ArgTipo
         Case ArgTipo = "R"  'Receitas
                With ComEmitirPor
                     .Clear
                     .AddItem "Emissão"
                     .AddItem "Pagamento"
                     .Text = "Pagamento"
                End With
     
         Case ArgTipo = "D"  'Despesas
                With ComEmitirPor
                     .Clear
                     .AddItem "Emissão"
                     .AddItem "Vencimento"
                     .Text = "Vencimento"
                End With
    End Select
End Sub

Private Sub SBuscaListBox(argIndex As Integer)
    Dim MidIndex As Integer
    Dim MinIndex As Integer
    Dim MaxIndex As Integer
    Dim s As String
    
    MinIndex = 0
    MaxIndex = ListEscolher(argIndex).ListCount - 1
    s = Trim(txtBusca(argIndex).Text)
    While 1
        MidIndex = (MinIndex + MaxIndex) / 2
        If MaxIndex < MinIndex Then
            ListEscolher(argIndex).ListIndex = -1
            Exit Sub
        End If
        If StrComp(s, Left$(ListEscolher(argIndex).List(MidIndex), Len(s)), 1) > 0 Then
            MinIndex = MidIndex + 1
        ElseIf StrComp(s, Left$(ListEscolher(argIndex).List(MidIndex), Len(s)), 1) < 0 Then
            MaxIndex = MidIndex - 1
        Else
            ListEscolher(argIndex).ListIndex = MidIndex
            Exit Sub
        End If
    Wend
End Sub

Private Sub SButtonIcon(argWhat As String)
'          If Dir$(IniPathImageArea & argWhat & ".ico") = vbNullString Then
'             mcroundbuttonReport(0).Picture = LoadPicture()
'          Else
'             mcroundbuttonReport(0).Picture = LoadPicture(IniPathImageArea & argWhat & ".ico")
'             mcroundbuttonReport(0).PicturePosition = fmPicturePositionRightCenter
'         End If
End Sub

Private Sub SToNew()
          Dim CountForArray As Integer
          Dim CountLists As Integer
          On Error GoTo 0
         
          For CountLists = 0 To ListEscolher.Count - 1
               ListEscolher(CountLists).Clear
               ListSelecionado(CountLists).Clear
          Next
          
          S_Message "Carregando os list de opções..."
                        Set CatalogTables.ActiveConnection = CnnConexao
                        'Abrindo tabela...
                        For CountForArray = 0 To UBound(pToReportOption)
                             If Trim(pToReportOption(CountForArray, 0)) <> vbNullString Then
                                 Set rstReport = CreateObject("ADODB.RecordSet")
                                 Set rstReport.ActiveConnection = CnnConexao
                                 rstReport.Open "Pesquisa_" & pToReportOption(CountForArray, 0), CnnConexao, adOpenKeyset, adLockReadOnly
                                 SLoadListCustomers CountForArray
                                 rstReport.Close
                             End If
                        Next

          TreeViewReport.SetFocus
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SStart(aSearch As String)
     
        On Error GoTo GoSSTart
        
        If actDateBegin.Text = vbNullString Or actDateEndBegin.Text = vbNullString Then
           S_ErroBox "As datas do periodo não podem ficar em branco.", _
                     "Digite os Periodo", _
                     "Validação de Campos"
           actDateBegin.SetFocus
           Exit Sub
        End If

        If Trim(aSearch) = vbNullString Then GoTo GoSSTart
        If Trim(ComForma.Text) = vbNullString Then ComForma.Text = "Sintetico"
        
        S_Message "Construir Opções de Filtro"
        Let FormaDoReport = IIf(Trim(ComForma.Text) = vbNullString, "Sintetico", ComForma.Text)
        Let FlagOrderByReport = IIf(Trim(ComOrdem.Text) = vbNullString, False, True)
        Let FlagDateReport = Trim(actDateBegin.Text) <> vbNullString And (actDateEndBegin.Text) <> vbNullString
        Let FlagWheelFoot = True
        Let FlagOrderByReport = False
        
        ReDim KeyEstrangeira(0 To 1)
        
        Let Formula = vbNullString
        Set pCrystalReport = Nothing
        Set pCrystalDatabase = Nothing
        Set pCrystalDatabaseTables = Nothing
        Set pCrystalSubReport = Nothing
        Sleep 4000
        
        S_Message "Montando formula e estrutura do relatório"
                        Select Case UCase(aSearch)
                               Case "CONTRATOS EMITIDOS"
                                       '  Let Formula = "not {Vendas_Orcamentos.FlagExclusao}  and "
                                       '  Let Formula = Formula & " {Vendas_Orcamentos.DataInicioContrato} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                       '                           CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                                                 
                                         
                                       '  Let TableInToReport = "Vendas_Orcamentos"
                                       '  Let KeyEstrangeira(0) = "ID_Cliente"
                                       '  Let FlagOrderByReport = False
                                       '  Let CrystalStructure = "rptContratosEmitidos.rpt"
                                       '  Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                       If ComForma.Text <> "Cancelados" And ComForma.Text <> "Não Renovados" And ComForma.Text <> "Por Usuario" And ComForma.Text <> "Por Vendedor" Then
                                                 CnnConexao.Execute "Delete * From Temp_RelatorioContratos"
                                                 If ComForma.Text = "Todos" Then SqlView = "SP_ReturnContratoEmitidos_Pedidos"
                                                 If ComForma.Text = "Locações" Then SqlView = "SP_ReturnContratoEmitidos_PedidosLocacao"
                                                 If ComForma.Text = "Renovações" Then SqlView = "SP_ReturnContratoEmitidos_PedidosRenovacao"
                                                 
                                                                                          
                                                 Set cmdContratosEmitidos.ActiveConnection = CnnConexao
                                                     cmdContratosEmitidos.CommandText = SqlView    '"SP_ReturnContratoEmitidos_Pedidos"
                                                 Set rstContratosEmitidos = cmdContratosEmitidos.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                                 
        '                                         Dim SqlView As String
        '                                         Dim DiasContrato As String
        '                                         Dim DataVencimentoLocacao As String
        '                                         Dim Contrato, axNumeroFatura, AxObra As String
                                                 Dim AxFormaPagamento As String
                                                 With rstContratosEmitidos
                                                     If .RecordCount > 0 Then .MoveFirst
                                                     Do While Not .EOF
                                                            axNumeroFatura = "."
                                                            AxObra = vbNullString
                                                            AxFormaPagamento = vbNullString
                                                            If Not IsNull(!DiasContrato) Then DiasContrato = !DiasContrato
                                                            If Not IsNull(!DataVencimentoLocacao) Then DataVencimentoLocacao = !DataVencimentoLocacao
                                                            If Not IsNull(!Contrato) Then Contrato = !Contrato
                                                            If Not IsNull(!Obra) Then AxObra = !Obra
                                                            If Not IsNull(!NumeroFatura) Then axNumeroFatura = !NumeroFatura
                                                            If Not IsNull(!FormaPagamento) Then AxFormaPagamento = !FormaPagamento
                                                            
                                                            If Contrato <> vbNullString Then
                                                                SqlView = "Insert into Temp_RelatorioContratos (ID_Orcamento, ID_Cliente, Obra, Contrato, Fatura, DataInicioContrato, DiasContrato, DataVencimentoContrato, Situacao, FormaPagamento, Total) " & _
                                                                           "Values (" & !ID_Orcamento & ", " & !ID_Cliente & ", '" & F_ChangerAccent(AxObra) & "', '" & !Contrato & "', '" & axNumeroFatura & "', '" & Format(!DataInicioContrato, "dd/mm/yyyy") & "', '" & DiasContrato & "', '" & DataVencimentoLocacao & "', '" & !Situacao & "', '" & AxFormaPagamento & "', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ")"
                                                            
                                                                 CnnConexao.Execute SqlView
                                                            End If
                                                            .MoveNext
                                                     Loop
                                                 End With
                                                 Set cmdContratosEmitidos = Nothing
                                                 rstContratosEmitidos.Close
                                                 
                                                 
                                                 Set cmdContratosEmitidos.ActiveConnection = CnnConexao
                                                     cmdContratosEmitidos.CommandText = "SP_ReturnContratoEmitidos_Manutencao"
                                                 Set rstContratosEmitidos = cmdContratosEmitidos.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                                 
                                                 With rstContratosEmitidos
                                                     If .RecordCount > 0 Then .MoveFirst
                                                     Do While Not .EOF
                                                            If !ID_Cliente <> vbNullString Then
                                                                    CnnConexao.Execute "Insert into Temp_RelatorioContratos (ID_Cliente, Obra, Contrato, Fatura,  DataInicioContrato, Situacao, Total) " & _
                                                                                       "Values (" & !ID_Cliente & ", '" & F_ChangerAccent(!Obra) & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & Format(!DataFatura, "dd/mm/yyyy") & "', 'MANUTENÇÃO'  , " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ")"
                                                            End If
                                                            .MoveNext
                                                     Loop
                                                 End With
                                                 rstContratosEmitidos.Requery
                                                 Set cmdContratosEmitidos = Nothing
                                                 rstContratosEmitidos.Close
                                                 
                                                 Set cmdContratosEmitidos.ActiveConnection = CnnConexao
                                                     cmdContratosEmitidos.CommandText = "SP_ReturnContratoEmitidos_Furos"
                                                 Set rstContratosEmitidos = cmdContratosEmitidos.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                                 With rstContratosEmitidos
                                                     If .RecordCount > 0 Then .MoveFirst
                                                     Do While Not .EOF
                                                            If !Contrato <> "" And !NumeroFatura <> "" And !DataFinalContrato <> "" Then
                                                                    CnnConexao.Execute "Insert into Temp_RelatorioContratos (ID_Cliente, Obra, Contrato, Fatura,  DataInicioContrato, DataVencimentoContrato, Situacao, Total) " & _
                                                                                       "Values (" & !ID_Cliente & ", '" & F_ChangerAccent(!Obra) & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & Format(!DataInicioContrato, "dd/mm/yyyy") & "', '" & Format(!DataFinalContrato, "dd/mm/yyyy") & "', 'FUROS' , " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ")"
                                                            End If
                                                            .MoveNext
                                                     Loop
                                                 End With
                                                 rstContratosEmitidos.Requery
                                                 Set cmdContratosEmitidos = Nothing
                                                 rstContratosEmitidos.Close
                                                 
                                                 Let Formula = "not {Temp_RelatorioContratos.FlagExclusao} "
                                                 Let TableInToReport = "Temp_RelatorioContratos"
                                         Else
                                                 If ComForma.Text = "Cancelados" Then
                                                      Let Formula = "not {Vendas_Orcamentos.FlagExclusao}  and {Vendas_Orcamentos.Situacao} = 'CANCELADO'  and "
                                                      Let Formula = Formula & " {Vendas_Orcamentos.DataExclusao} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                         CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"

                                                 Else
                                                      Let Formula = "not {Vendas_Orcamentos.FlagExclusao}  and {Vendas_Orcamentos.Situacao} <> 'CANCELADO' and not {Vendas_Orcamentos.FlagRenovado} and "
                                                      Let Formula = Formula & " {Vendas_Orcamentos.DataInicioContrato} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                         CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                                 End If
                                                 If ComForma.Text = "Por Vendedor" Then
                                                      Let Formula = "not {Vendas_Orcamentos.FlagExclusao}  and {Vendas_Orcamentos.Situacao} <> 'CANCELADO' and "
                                                      Let Formula = Formula & " {Vendas_Orcamentos.DataInicioContrato} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                         CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                                 
                                                 End If
                                                 Let TableInToReport = "Vendas_Orcamentos"
                                         End If
                                         If ComForma.Text = "Por Vendedor" Then
                                              Let KeyEstrangeira(0) = "ID_Vendedor"
                                         Else
                                               If ComForma.Text = "Por Usuario" Then
                                                    Let KeyEstrangeira(0) = "ID_Vendedor"
                                               Else
                                                    Let KeyEstrangeira(0) = "ID_Cliente"
                                               End If
                                         End If
                                         
                                         If ComForma.Text <> "Não Renovados" Then
                                              Let CrystalStructure = IIf(ComForma.Text = "Cancelados", "rptContratosCancelados.rpt", "rptContratosEmitidos.rpt")
                                         Else
                                               Let CrystalStructure = "rptContratosNaoRenovados.rpt"
                                         End If
                                         If ComForma.Text = "Por Vendedor" Then Let CrystalStructure = "rptContratosPorVendedor.rpt"
                                         If ComForma.Text = "Por Usuario" Then Let CrystalStructure = "rptContratosPorUsuario.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                       
                                 Case "CONTRATOS POR CLIENTE"
                                          Formula = ""
                                         If comStatus.Text = "Abertos" Then Let Formula = "{Vendas_Orcamentos.Situacao} <> 'ENCERRADO' and not {Vendas_Orcamentos.FlagRenovado} and "
                                         If comStatus.Text = "Encerrados" Then Let Formula = "{Vendas_Orcamentos.Situacao} = 'ENCERRADO' and "
                                         
                                         Let Formula = Formula & " not {Vendas_Orcamentos.FlagExclusao}  and {Vendas_Orcamentos.Situacao} <> 'CANCELADO'  and "
                                         Let Formula = Formula & " {Vendas_Orcamentos.DataInicioContrato} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_Orcamentos"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = IIf(ComForma.Text = "Sintetico", "rptContratosPorCliente.rpt", "rptContratosPorClienteAnalitico.rpt")
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "CONTRATOS NÃO FATURADOS"
                                         'Let Formula = "not {Vendas_Orcamentos.FlagExclusao}  and  isnull({Vendas_Orcamentos.NumeroFatura}) and  "
                                         Let Formula = "not {Vendas_Orcamentos.FlagExclusao}   and  isnull({Vendas_Orcamentos.DataFatura}) and  "
                                         Let Formula = Formula & " {Vendas_Orcamentos.DataInicioContrato} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_Orcamentos"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = "rptContratosNaoFaturados.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "CONTRATOS POR VENCIMENTO"
                                         Let Formula = "not {Vendas_Orcamentos.FlagExclusao} and {Vendas_Orcamentos.FlagRenovado} = False and {Vendas_Orcamentos.Situacao} <> 'ENCERRADO' and  {Vendas_Orcamentos.Situacao} <> 'CANCELADO'  and "
                                         Let Formula = Formula & " {Vendas_Orcamentos.DataVencimentoLocacao} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_Orcamentos"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = "rptContratosPorVencimento.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                  Case "CONTRATOS ENCERRADOS"
                                         Let Formula = "not {Vendas_Orcamentos.FlagExclusao}  and {Vendas_Orcamentos.SubContrato} = '01' and "
                                         Let Formula = Formula & " {Vendas_Orcamentos.DataEncerramento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_Orcamentos"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = "rptContratosEncerrados.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                  
                                  Case "CONTRATOS RENOVADOS"
                                         Let Formula = "not {Vendas_Orcamentos.FlagExclusao}  and {Vendas_Orcamentos.SubContrato} <> '01' and "
                                         Let Formula = Formula & " {Vendas_Orcamentos.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_Orcamentos"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = "rptContratosRenovados.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                  
                                  Case "CONTRATOS COM SUBLOCAÇÃO"
                                         Let Formula = "not {Vendas_Orcamentos.FlagExclusao}  and not isnull({Vendas_Orcamentos.SubLocacao})  and "
                                         Let Formula = Formula & " {Vendas_Orcamentos.DataInicioContrato} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_Orcamentos"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = "rptContratosComSubLocacao.rpt"
                                 Case "POSIÇÃO DE ESTOQUE"
                                         Let Formula = "not {SP_ReturnProdutosPosicaoEstoque.FlagExclusao} "
                                         Let TableInToReport = "SP_ReturnProdutosPosicaoEstoque"
                                         Let KeyEstrangeira(0) = "ID_Produto"
                                         Let CrystalStructure = "rptPosicaoEstoque.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "POSIÇÃO DE ESTOQUE - ACESSÓRIOS"
                                         
                                         Set cmdContratosEmitidos.ActiveConnection = CnnConexao
                                             cmdContratosEmitidos.CommandText = "SP_ReturnPosicaoEstoqueAcessorios"
                                         Set rstContratosEmitidos = cmdContratosEmitidos.Execute(, , adCmdStoredProc)
                                         With rstContratosEmitidos
                                             If .RecordCount > 0 Then .MoveFirst
                                             Do While Not .EOF
                                                    If !ID_Componente <> "" Then
                                                        If Not IsNull(!EmObras) Then
                                                              CnnConexao.Execute "Update Vendas_CadastroComponentes set EmObras = " & !EmObras & " Where ID_Componente = " & !ID_Componente
                                                        End If
                                                    End If
                                                    .MoveNext
                                             Loop
                                         End With
                                         rstContratosEmitidos.Requery
                                    
                                         'Let Formula = "not {SP_ReturnPosicaoEstoqueAcessorios.FlagExclusao} "
                                         'Let TableInToReport = "SP_ReturnPosicaoEstoqueAcessorios"
                                         Let Formula = "not {Vendas_CadastroComponentes.FlagExclusao} "
                                         Let TableInToReport = "Vendas_CadastroComponentes"
                                         Let KeyEstrangeira(0) = "ID_Componente"
                                         Let CrystalStructure = "rptPosicaoEstoqueAcessorios.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "ESTOQUE VALORIZADO"
                                         Let TableInToReport = "SP_ReturnRelatorioEstoqueValorizado"   '"SP_ReturnPosicaoEstoqueValorizado"
                                         Let KeyEstrangeira(0) = "ID_Produto"
                                         Let CrystalStructure = "rptPosicaoEstoqueValorizado.rpt"
                                 Case "EQUIPAMENTOS LOCADOS"
                                         'If Left(EmpresaNome, 2) = "WG" Then
                                              Let Formula = "not {Vendas_Orcamentos.FlagExclusao} and {Vendas_Orcamentos.Situacao} <> 'ENCERRADO' and {Vendas_Orcamentos.Situacao} <> 'CANCELADO' and not {Vendas_Orcamentos.FlagRenovado} "
                                              Let TableInToReport = "Vendas_OrcamentosEquipamento"
                                              Let KeyEstrangeira(0) = "ID_Equipamento"
                                              'Let KeyEstrangeira(0) = "ID_Produto"
                                         'Else
                                         '     Let Formula = "not {Vendas_CadastroProdutosPatrimonio.FlagExclusao}  and   {Vendas_CadastroProdutosPatrimonio.ID_Cliente} > 0 "
                                         '     Let TableInToReport = "Vendas_CadastroProdutosPatrimonio"
                                         '     Let KeyEstrangeira(0) = "ID_Produto"
                                         'End If
                                         
                                         'Let CrystalStructure = "rptEquipamentosLocadosNew.rpt"
                                         'Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                        
                                              'Let Formula = "not {SP_ReturnRelatorioEquipamentosLocados.FlagExclusao}"
                                              'Let TableInToReport = "SP_ReturnRelatorioEquipamentosLocados"
                                              'Let KeyEstrangeira(0) = "ID_Equipamento"
                                              'Let KeyEstrangeira(0) = "ID_Produto"
                                         'Else
                                         '     Let Formula = "not {Vendas_CadastroProdutosPatrimonio.FlagExclusao}  and   {Vendas_CadastroProdutosPatrimonio.ID_Cliente} > 0 "
                                         '     Let TableInToReport = "Vendas_CadastroProdutosPatrimonio"
                                         '     Let KeyEstrangeira(0) = "ID_Produto"
                                         'End If
                                         
                                         Let CrystalStructure = "rptEquipamentosLocadosNew2.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "EQUIPAMENTOS LOCADOS POR CLIENTE"
                                         'If Left(EmpresaNome, 2) = "WG" Or Left(EmpresaNome, 8) = "FERNANDA" Then
                                                Let Formula = "not {Vendas_Orcamentos.FlagExclusao} and {Vendas_Orcamentos.Situacao} <> 'ENCERRADO' and {Vendas_Orcamentos.Situacao} <> 'CANCELADO' and {Vendas_Orcamentos.FlagRenovado} = False "
                                                Let Formula = Formula & "and {Vendas_OrcamentosEquipamento.Quantidade} - {Vendas_OrcamentosEquipamento.QuantidadeDevolvida} > 0 "
                                                Let TableInToReport = "Vendas_Orcamentos"
                                                Let KeyEstrangeira(0) = "ID_Cliente"
                                         'Else
                                         '       Let Formula = "not {Vendas_CadastroProdutosPatrimonio.FlagExclusao} and {Vendas_CadastroProdutosPatrimonio.ID_Cliente} > 0 "
                                         '       Let TableInToReport = "Vendas_CadastroProdutosPatrimonio"
                                         '       Let KeyEstrangeira(0) = "ID_Cliente"
                                         'End If
                                         Let CrystalStructure = "rptEquipamentosLocadosPorCliente.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "ACESSORIOS LOCADOS POR OBRA"
                                          Let Formula = "not {Vendas_Orcamentos.FlagExclusao} and not {Vendas_Orcamentos.FlagRenovado} and {Vendas_Orcamentos.Situacao} <> 'ENCERRADO' and {Vendas_Orcamentos.Situacao} <> 'CANCELADO' "
                                              Let Formula = Formula & "and {Vendas_OrcamentosAcessorios.Quantidade} - {Vendas_OrcamentosAcessorios.QuantidadeDevolvida} > 0 "
                                              Let TableInToReport = "Vendas_Orcamentos"
                                         Let KeyEstrangeira(0) = "ID_Obra"
                                         Let CrystalStructure = "rptAcessoriosLocadosPorObra.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "EQUIPAMENTOS LOCADOS POR OBRA"
                                         'If Left(EmpresaNome, 2) = "WG" Or Left(EmpresaNome, 8) = "FERNANDA" Then
                                              Let Formula = "not {Vendas_Orcamentos.FlagExclusao} and not {Vendas_Orcamentos.FlagRenovado} and {Vendas_Orcamentos.Situacao} <> 'ENCERRADO' and {Vendas_Orcamentos.Situacao} <> 'CANCELADO' "
                                              Let Formula = Formula & "and {Vendas_OrcamentosEquipamento.Quantidade} - {Vendas_OrcamentosEquipamento.QuantidadeDevolvida} > 0 "
                                              Let TableInToReport = "Vendas_Orcamentos"
                                         'Else
                                         '     Let Formula = "not {Vendas_CadastroProdutosPatrimonio.FlagExclusao} and {Vendas_CadastroProdutosPatrimonio.ID_Obra} > 0 "
                                         '     Let TableInToReport = "Vendas_CadastroProdutosPatrimonio"
                                         'End If
                                         Let KeyEstrangeira(0) = "ID_Obra"
                                         Let CrystalStructure = "rptEquipamentosLocadosPorObra.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "EQUIPAMENTOS DISPONIVEIS"
                                         Let Formula = "not {Vendas_CadastroProdutosPatrimonio.FlagExclusao} and   {Vendas_CadastroProdutosPatrimonio.ID_Cliente} = 0"
                                         Let TableInToReport = "Vendas_CadastroProdutosPatrimonio"
                                         Let KeyEstrangeira(0) = "ID_Produto"
                                         Let CrystalStructure = "rptEquipamentosDisponiveis.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "EQUIPAMENTOS DISPONIVEIS E LOCADOS"
                                         Let Formula = "not {Vendas_CadastroProdutosPatrimonio.FlagExclusao} "
                                         Let TableInToReport = "Vendas_CadastroProdutosPatrimonio"
                                         Let KeyEstrangeira(0) = "ID_Produto"
                                         Let CrystalStructure = "rptEquipamentosDisponiveiseLocados.rpt"
                                 Case "EQUIPAMENTOS DEVOLVIDOS PARCIALMENTE"
                                         Let Formula = "not {Vendas_DevolucoesParciais.FlagExclusao} "
                                         Let Formula = Formula & "and {Vendas_DevolucoeParciaisItens.DataDevolucao} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_DevolucoesParciais"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = "rptEquipamentosDevolvidos.rpt"
                                 
                                 Case "MOVIMENTAÇÃO DE EQUIPAMENTOS"
                                         Let Formula = "not {Vendas_OrcamentosEquipamento.FlagExclusao} "
                                         Let Formula = Formula & "and {Vendas_Orcamentos.DataInicioContrato} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_OrcamentosEquipamento"
                                         Let KeyEstrangeira(0) = IIf(ComForma.Text = "Patrimonios", "Patrimonio", "ID_Equipamento")
                                         Let CrystalStructure = "rptEquipamentosMovimentacao.rpt"
                                  Case "RENTABILIDADE POR EQUIPAMENTO"
                                         Let Formula = "not {Vendas_OrcamentosEquipamento.FlagExclusao} "
                                         Let Formula = Formula & "and {Vendas_Orcamentos.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_OrcamentosEquipamento"
                                         Let KeyEstrangeira(0) = "ID_Equipamento"
                                         Let CrystalStructure = "rptRentabilidadePorEquipamento.rpt"
                                  Case "RENTABILIDADE POR ACESSORIO"
                                         Let Formula = "not {Vendas_OrcamentosAcessorios.FlagExclusao} "
                                         Let Formula = Formula & "and {Vendas_OrcamentosAcessorios.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_OrcamentosAcessorios"
                                         Let KeyEstrangeira(0) = "ID_Acessorio"
                                         Let CrystalStructure = "rptRentabilidadePorAcessorio.rpt"
                                  Case "HISTORICO DE LOCAÇÃO POR CLIENTE"
                                         Let Formula = "not {Vendas_OrcamentosEquipamento.FlagExclusao} and "
                                         Let Formula = Formula & " {Vendas_OrcamentosEquipamento.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_Orcamentos"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = "rptHistoricoEquipamentosLocadosPorCliente.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "RELAÇÃO DE ORÇAMENTOS"
                                         If comStatus.Text = "Aprovado" Then Let Formula = "not {Eventos_OrcamentosEquipamentos.FlagExclusao}  and {Eventos_OrcamentosEquipamentos.FlagAprovado} and "
                                         If comStatus.Text = "Aberto" Then Let Formula = "not {Eventos_OrcamentosEquipamentos.FlagExclusao}  and not {Eventos_OrcamentosEquipamentos.FlagAprovado} and "
                                         If comStatus.Text = "Ambos" Then Let Formula = "not {Eventos_OrcamentosEquipamentos.FlagExclusao}  and "
                                         
                                         Let Formula = Formula & " {Eventos_OrcamentosEquipamentos.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                        
                                         Let TableInToReport = "Eventos_OrcamentosEquipamentos"
                                         Let KeyEstrangeira(0) = "ID_Vendedor"
                                         Let CrystalStructure = "rptRelacaoOrcamentosEquipamentos.rpt"
                                 Case "RELAÇÃO DE NOTAS FISCAIS"
                                         Let Formula = "not {Faturamento_NotasFiscais.FlagExclusao}  and  "
                                         Let Formula = Formula & " {Faturamento_NotasFiscais.DataEmissao} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                        
                                         Let TableInToReport = "Faturamento_NotasFiscais"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = "rptRelacaoNotasFiscais.rpt"
                                 Case "RELAÇÃO DE FATURAS"
                                        ' Let Formula = "not {Vendas_Orcamentos.FlagExclusao} and "
                                        ' Let Formula = Formula & " {Vendas_Orcamentos.DataFatura} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                        '                          CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and {Financeiro_Financas.FlagOperacao} and  "
                                         Let Formula = Formula & " {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                        
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "rptRelacaoFaturas.rpt"
                                 Case "RELAÇÃO DE FATURAS CANCELADAS"
                                         Let Formula = "{Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.FlagCancelado} and "
                                         Let Formula = Formula & " {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                        
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "rptRelacaoFaturasCanceladas.rpt"
                                         
                                 Case "RELAÇÃO DE FATURAS CONTABILIDADE"
                                         'Let Formula = "not {Financeiro_Financas.FlagExclusao}  and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.Tipo} = '1' and "
                                       'Let Formula = "not {Financeiro_Financas.FlagExclusao}  and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.Tipo} = '1' and "
                                         Let Formula = "{Financeiro_Financas.FlagOperacao}  and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.Tipo} = '1' and "
                                         Let Formula = Formula & " {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                        
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "rptRelacaoFaturasContabilidade.rpt"
                                 
                                 Case "RELAÇÃO DE FRETES"
                                         Let Formula = "not {Vendas_Orcamentos.FlagExclusao} and {Vendas_Orcamentos.ValorFrete} > 0 and  "
                                         Let Formula = Formula & " {Vendas_Orcamentos.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_Orcamentos"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = "rptRelacaoFretes.rpt"
                                 
                                 Case "COMISSÃO DE VENDEDORES"
                                         SCalculaComissoes
                                         Let Formula = "not {Temp_Comissoes.FlagExclusao} "
                                         If CalcularComissaoDataPagamento Then
                                                If ComForma.Text = "Faturas Recebidas" Then
                                                        Let Formula = Formula & "and {Temp_Comissoes.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                                 CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                                Else
                                                        'Let Formula = Formula & "and isnull{Temp_Comissoes.DataPagamento} "
                                                End If
                                         Else
                                                Let Formula = Formula & "and {Temp_Comissoes.DataInicioContrato} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                             CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         End If
                                         Let TableInToReport = "Temp_Comissoes"
                                         Let KeyEstrangeira(0) = "ID_Vendedor"
                                         Let CrystalStructure = IIf(CalcularComissaoDataPagamento, "rptComissaoVendedores.rpt", "rptComissaoVendedoresDataFatura.rpt")
                                         Let AxObservacao = "Comissões Referente ao periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                 Case "CURVA ABC DE CLIENTES"
                                         CnnConexao.Execute "Delete * From Temp_Comissoes"
                                         Set cmdCurvaABC.ActiveConnection = CnnConexao
                                             cmdCurvaABC.CommandText = "SP_ReturnCurvaABCClientesOrcamentos"
                                         Set rstCurvaABC = cmdCurvaABC.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                         With rstCurvaABC
                                             If .RecordCount > 0 Then .MoveFirst
                                             Do While Not .EOF
                                                    CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, Total) " & _
                                                                       "Values (" & !ID_Cliente & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                                                    .MoveNext
                                             Loop
                                         End With
                                         Set cmdCurvaABC = Nothing
                                         rstCurvaABC.Close
                                         Let Formula = "not {Temp_Comissoes.FlagExclusao} "
                                         Let TableInToReport = "Temp_Comissoes"
                                         Let KeyEstrangeira(0) = "ID_Vendedor"
                                         Let CrystalStructure = "rptCurvaABCClientes.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 
                                 Case "CURVA ABC DE EQUIPAMENTOS"
                                         CnnConexao.Execute "Delete * From Temp_Comissoes"
                                         Set cmdCurvaABC.ActiveConnection = CnnConexao
                                             cmdCurvaABC.CommandText = "SP_ReturnCurvaABCProdutosOrcamentos"
                                         Set rstCurvaABC = cmdCurvaABC.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                         With rstCurvaABC
                                             If .RecordCount > 0 Then .MoveFirst
                                             Do While Not .EOF
                                                    CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, Total) " & _
                                                                       "Values (" & !ID_Equipamento & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                                                    .MoveNext
                                             Loop
                                         End With
                                         Set cmdCurvaABC = Nothing
                                         rstCurvaABC.Close
                                         Let Formula = "not {Temp_Comissoes.FlagExclusao} "
                                         Let TableInToReport = "Temp_Comissoes"
                                         Let KeyEstrangeira(0) = "ID_Vendedor"
                                         Let CrystalStructure = "rptCurvaABCProdutos.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                 Case "CLIENTES INATIVOS"
                                        Dim rstTemp As New ADODB.Recordset
                                        Dim cmdTemp As New ADODB.Command
                                        If Not IsNumeric(TxtSaldoInicial.Text) Then Exit Sub
                                        
                                        actDateBegin.Text = Date - TxtSaldoInicial.Text
                                        actDateEndBegin.Text = Date
                                        CnnConexao.Execute "Delete * from Temp_Relatorio"
                                        Set cmdTemp.ActiveConnection = CnnConexao
                                            cmdTemp.CommandText = "SP_ReturnClientesInativos"
                                        Set rstTemp = cmdTemp.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                        With rstTemp
                                            If .RecordCount > 0 Then
                                               Do While Not .EOF
                                                        CnnConexao.Execute "Insert into Temp_Relatorio (ID_Cliente) " & _
                                                                           "Values (" & !ID_Cliente & ")"
                                
                                                        .MoveNext
                                               Loop
                                             End If
                                        End With
                                        Let Formula = "not {Temp_Relatorio.FlagExclusao}"
                                        Let TableInToReport = "Temp_Relatorio"
                                        Let KeyEstrangeira(0) = "ID_Cliente"
                                        Let CrystalStructure = "rptClientesInativos.rpt"
                                        Let AxObservacao = CStr(TxtSaldoInicial.Text) & " DIAS"
                                        
                                 
                                 Case "A RECEBER"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0 "
                                         If ComEmitirPor.Text = "Vencimento" Then
                                                Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Else
                                                Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         End If
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "Rel_ContasAReceberPor" & ComEmitirPor.Text & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "A RECEBER POR BANCO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Banco"
                                         Let CrystalStructure = "Rel_ContasAReceberPorBanco.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "A RECEBER POR CLIENTE"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         'Let CrystalStructure = "Rel_ContasAReceberPorCliente.rpt"
                                         Let CrystalStructure = "Rel_ContasAReceberPorClienteAnalitico.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "A RECEBER POR GRUPO E SUBGRUPO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_SubGrupo"
                                         Let KeyEstrangeira(1) = "ID_SubGrupo"
                                         Let CrystalStructure = "Rel_ContasAReceberPorGrupoESubGrupo" & FormaDoReport & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "CAIXA DIARIO"
                                         CnnConexao.Execute "Delete * From Temp_CaixaDiario"
                                                                                  
                                         Set cmdReceitas.ActiveConnection = CnnConexao
                                             cmdReceitas.CommandText = "SP_ReturnCaixaDiarioReceitas"
                                         Set rstReceitas = cmdReceitas.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                         
                                         With rstReceitas
                                             If .RecordCount > 0 Then .MoveFirst
                                             Do While Not .EOF
                                                    CnnConexao.Execute "Insert into Temp_CaixaDiario (ID_Lancamento, Nome, ValorEntrada, ValorSaida , DataPagamento, ID_FormaPagamento, FormaPagamento, TipoLancamento ) " & _
                                                                       "Values (" & !ID_Financas & ", '" & F_ChangerAccentBD(!Nome) & "', " & Replace(Replace(!ValorPago, ".", ""), ",", ".") & ", 0, '" & !DataPagamento & "', " & !ID_FormaPagamento & ", '" & !FormaPagamento & "', 'ENTRADA'" & ")"
                                                    .MoveNext
                                             Loop
                                         End With
                                         Set cmdReceitas = Nothing
                                         rstReceitas.Close
                                         
                                         Set cmdReceitas.ActiveConnection = CnnConexao
                                             cmdReceitas.CommandText = "SP_ReturnCaixaDiarioReceitasParciais"
                                         Set rstReceitas = cmdReceitas.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                         
                                         With rstReceitas
                                             If .RecordCount > 0 Then .MoveFirst
                                             Do While Not .EOF
                                                    CnnConexao.Execute "Insert into Temp_CaixaDiario (ID_Lancamento, Nome, ValorEntrada, ValorSaida , DataPagamento, ID_FormaPagamento, FormaPagamento, TipoLancamento ) " & _
                                                                       "Values (" & !ID_Financas & ", '" & F_ChangerAccentBD(!Nome) & "', " & Replace(Replace(!ValorPago, ".", ""), ",", ".") & ", 0, '" & !data & "', " & !ID_FormaDePagamento & ", '" & !FormaPagamento & "', 'ENTRADA'" & ")"
                                                    .MoveNext
                                             Loop
                                         End With
                                         Set cmdReceitas = Nothing
                                         rstReceitas.Close
                                         
                                         Set cmdDespesas.ActiveConnection = CnnConexao
                                             cmdDespesas.CommandText = "SP_ReturnCaixaDiarioDespesas"
                                         Set rstDespesas = cmdDespesas.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                         
                                         With rstDespesas
                                             If .RecordCount > 0 Then .MoveFirst
                                             Do While Not .EOF
                                                   CnnConexao.Execute "Insert into Temp_CaixaDiario (ID_Lancamento, Nome, ValorEntrada, ValorSaida, DataPagamento, ID_FormaPagamento, FormaPagamento, TipoLancamento ) " & _
                                                                       "Values (" & !ID_Financas & ",'" & !Nome & "', 0," & Replace(Replace(!ValorPago, ".", ""), ",", ".") & ", '" & !DataPagamento & "', " & !ID_FormaPagamento & ", '" & !Descricao & "', 'SAIDA'" & ")"
                                                    .MoveNext
                                             Loop
                                         End With
                                         Set cmdDespesas = Nothing
                                         rstDespesas.Close
                                         Let Formula = "not {Temp_CaixaDiario.FlagExclusao} "
                                         Let TableInToReport = "Temp_CaixaDiario"
                                         Let KeyEstrangeira(0) = "ID_FormaPagamento"
                                         Let CrystalStructure = "rptCaixaDiario.rpt"
                                 Case "RECEBIDAS"
'                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}>0"
'                                         Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
'                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
'                                         Let TableInToReport = "Financeiro_Financas"
'                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
'                                         Let CrystalStructure = "Rel_ContasRecebidas.rpt"
'                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                          SDadosImpressao False
                                        
                                         Let SqlView = "Select * From Temp_Relatorio " & _
                                                       "Where ((Temp_Relatorio.FlagExclusao)=False) "

                                         Set rstTempRelatorio = CreateObject("ADODB.RecordSet")
                                         Set rstTempRelatorio.ActiveConnection = CnnConexao
                                             rstTempRelatorio.Open SqlView, , adOpenKeyset, adCmdTable
                                        
                                         Let Formula = "not {Temp_Relatorio.FlagExclusao} "
                                         Let TableInToReport = "Temp_Relatorio"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasRecebidas.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                Case "RECEBIDAS POR BANCO"
'                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}<>0"
'                                         Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
'                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
'                                         Let TableInToReport = "Financeiro_Financas"
'                                         Let KeyEstrangeira(0) = "ID_Banco"
'                                         Let CrystalStructure = "Rel_ContasRecebidasPorBanco.rpt"
'                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         SDadosImpressao False
                                        
                                         SqlView = "Select * From Temp_Relatorio " & _
                                                   "Where ((Temp_Relatorio.FlagExclusao)=False) "

                                         Set rstTempRelatorio = CreateObject("ADODB.RecordSet")
                                         Set rstTempRelatorio.ActiveConnection = CnnConexao
                                             rstTempRelatorio.Open SqlView, , adOpenKeyset, adCmdTable
                                        
                                         Let Formula = "not {Temp_Relatorio.FlagExclusao} "
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Banco"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasRecebidasPorBanco.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text

                                 Case "RECEBIDAS POR CLIENTE"
'                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}<>0"
'                                         Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
'                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
'                                         Let TableInToReport = "Financeiro_Financas"
'                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
'                                         Let CrystalStructure = "Rel_ContasRecebidasPorCliente.rpt"
'                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         SDadosImpressao False
                                        
                                         Let SqlView = "Select * From Temp_Relatorio " & _
                                                       "Where ((Temp_Relatorio.FlagExclusao)=False) "

                                         Set rstTempRelatorio = CreateObject("ADODB.RecordSet")
                                         Set rstTempRelatorio.ActiveConnection = CnnConexao
                                             rstTempRelatorio.Open SqlView, , adOpenKeyset, adCmdTable
                                        
                                         Let Formula = "not {Temp_Relatorio.FlagExclusao} "
                                         Let TableInToReport = "Temp_Relatorio"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasRecebidasPorCliente.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text

                                 Case "RECEBIDAS POR GRUPO E SUBGRUPO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}<>0"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Financas"
                                         Let KeyEstrangeira(1) = "ID_SubGrupo"
                                         Let CrystalStructure = "Rel_ContasRecebidasPorGrupoESubGrupo" & FormaDoReport & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "A RECEBER E RECEBIDAS"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao}"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         'Let CrystalStructure = "Rel_ContasRecebidasENaoRecebidas" & FormaDoReport & ".rpt"
                                         Let CrystalStructure = "Rel_ContasRecebidasENaoRecebidasAnalítico.rpt"
                                  Case "RELAÇÃO DE COBRANÇA"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0 "
                                         Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "rptRelacaoCobranca.rpt"
                                         Let AxObservacao = "Clientes Atrasados em " & actDateEndBegin.Text
                                  
                                  Case "RELAÇÃO DE FATURAMENTO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and {Financeiro_Financas.FlagOperacao} "
                                         Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "rptRelacaoFaturamento.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                 Case "RELAÇÃO DE FATURAMENTO POR GRUPO E SUBGRUPO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and {Financeiro_Financas.FlagOperacao} "
                                         Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "rptRelacaoFaturamentoSubGrupo" & FormaDoReport & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "POSIÇÃO DE CLIENTES"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao}"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "Rel_PosicaoDeClientes.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
'                                          SDadosImpressao True
'                                          Let SqlView = "Select * From Temp_Relatorio " & _
'                                                                "Where ((Temp_Relatorio.FlagExclusao)=False) "
'
'                                         Set rstTempRelatorio = CreateObject("ADODB.RecordSet")
'                                         Set rstTempRelatorio.ActiveConnection = CnnConexao
'                                         rstTempRelatorio.Open SqlView, , adOpenKeyset, adCmdTable
'
'                                         Let Formula = "not {Temp_Relatorio.FlagExclusao} "
'                                         Let TableInToReport = "Temp_Relatorio"
'                                         Let KeyEstrangeira(0) = "ID_Cliente"
'                                         Let FlagOrderByReport = False
'                                         Let CrystalStructure = "Rel_PosicaoDeClientes.rpt"
'                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "PAGAMENTOS E RECEBIMENTOS"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao}"
                                         Let Formula = Formula & "and {Financeiro_Financas.Vencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let KeyEstrangeira(1) = "ID_Banco"
                                         Let KeyEstrangeira(2) = "ID_SubGrupo"
                                         Let CrystalStructure = "Rel_PagamentosERecebimentos.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "PAGAMENTOS E RECEBIMENTOS POR SUBGRUPO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_SubGrupo"
                                        'Let KeyEstrangeira(1) = "ID_Banco"
                                        'Let KeyEstrangeira(2) = "ID_SubGrupo"
                                         Let CrystalStructure = "Rel_PagamentosERecebimentosPorGrupo" & FormaDoReport & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                 Case "FLUXO DE CAIXA REALIZADO"
                                         
                                         If TxtSaldoInicial.Text = "" Then TxtSaldoInicial.Text = 0
                                         
                                         CnnConexao.Execute "Delete * from Temp_Relatorio"
                                         
                                         Let axSaldoInicial = Format(TxtSaldoInicial.Text, cMaskCurrency)
                                                                                  
                                         Set cmdFluxoReceitas.ActiveConnection = CnnConexao
                                             cmdFluxoReceitas.CommandText = "SP_FluxoCaixaReceitas"
                                         Set rstFluxoReceitas = cmdFluxoReceitas.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                         
                                         With rstFluxoReceitas
                                             If .RecordCount > 0 Then .MoveFirst
                                             Do While Not .EOF
                                                    If IsNull(!Nome) Then
                                                       Nome = "NÃO ENCONTRADO NO BANCO DE DADOS"
                                                    Else
                                                       Nome = !Nome
                                                    End If
                                                    CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, DataRegistro, Vencimento, Estabelecimento, SubGrupo, Lancamento, Nota, ValorCredito, Debito, SaldoInicial) " & _
                                                                       "Values (" & EmpresaID & ", '" & Format(!DataCadastro, "dd/mm/yyyy") & "', '" & Format(!DataPagamento, "dd/mm/yyyy") & "', '" & F_ChangerAccentBD(Nome) & "', '" & !SubGrupo & "', " & !ID_Financas & ", '" & !NotaFiscal & "', " & Replace(Replace(!Valor, ".", ""), ",", ".") & ", 0, " & Replace(Replace(axSaldoInicial, ".", ""), ",", ".") & ")"
                                                    .MoveNext
                                             Loop
                                         End With
                                         rstFluxoReceitas.Close
                                         
                                         Set cmdFluxoDespesas.ActiveConnection = CnnConexao
                                             cmdFluxoDespesas.CommandText = "SP_FluxoCaixaDespesas"
                                         Set rstFluxoDespesas = cmdFluxoDespesas.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                         With rstFluxoDespesas
                                             If .RecordCount > 0 Then .MoveFirst
                                             Do While Not .EOF
                                                    If IsNull(!Nome) Then
                                                       Nome = "NÃO ENCONTRADO NO BANCO DE DADOS"
                                                    Else
                                                       Nome = !Nome
                                                    End If
                                                    CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, DataRegistro, Vencimento, Estabelecimento, SubGrupo, Lancamento, Nota, ValorDebito, Debito, SaldoInicial) " & _
                                                                       "Values (" & EmpresaID & ", '" & Format(!DataCadastro, "dd/mm/yyyy") & "', '" & Format(!DataPagamento, "dd/mm/yyyy") & "', '" & F_ChangerAccentBD(Nome) & "', '" & !SubGrupo & "', " & !ID_Financas & ", '" & !NotaFiscal & "', " & Replace(Replace(!Valor, ".", ""), ",", ".") & ", 1, " & Replace(Replace(axSaldoInicial, ".", ""), ",", ".") & ")"
                                                    .MoveNext
                                             Loop
                                             .Close
                                         End With
                                         
                                         SqlView = "Select * From Temp_Relatorio order by Vencimento, Lancamento "
                                         Set rstFluxoDeCaixa = CreateObject("ADODB.RecordSet")
                                         Set rstFluxoDeCaixa.ActiveConnection = CnnConexao
                                         rstFluxoDeCaixa.Open SqlView, , adOpenKeyset, adCmdTable
                                         With rstFluxoDeCaixa
                                              If .RecordCount > 0 Then .MoveFirst
                                              Let PrimeiroLcto = True
                                              
                                              Do While Not .EOF
                                                 IDBalanco = !ID_Balanco
                                                 If PrimeiroLcto Then
                                                     PrimeiroLcto = False
                                                     axSaldoInicialLcto = axSaldoInicial + !ValorCredito - !ValorDebito
                                                     axSaldoAcumulado = axSaldoInicialLcto
                                                     
                                                     CnnConexao.Execute ("Update Temp_Relatorio set AcumuladoDoDia = " & Replace(Replace(axSaldoInicial, ".", ""), ",", ".") & _
                                                                         " Where ID_Balanco =  " & IDBalanco)
                                                     
                                                 Else
                                                     axSaldoAcumulado = axSaldoAcumulado + !ValorCredito - !ValorDebito
                                                     CnnConexao.Execute ("Update Temp_Relatorio set AcumuladoDoDia = " & Replace(Replace(axSaldoAcumulado, ".", ""), ",", ".") & _
                                                                         " Where ID_Balanco =  " & IDBalanco)
                                                 End If
                                                 'axSaldoAcumulado = axSaldoAcumulado + !ValorCredito - !ValorDebito
                                                 .MoveNext
                                              Loop
                                         End With
                                         
                                         Let TableInToReport = "Temp_Relatorio"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "rptFluxoDeCaixa.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                 Case "FLUXO DE CAIXA PROGRAMADO"
                                         If TxtSaldoInicial.Text = "" Then TxtSaldoInicial.Text = 0
                                         
                                         CnnConexao.Execute "Delete * from Temp_Relatorio"
                                         
                                         Let axSaldoInicial = Format(TxtSaldoInicial.Text, cMaskCurrency)
                                                                                  
                                         Set cmdFluxoReceitas.ActiveConnection = CnnConexao
                                             cmdFluxoReceitas.CommandText = "SP_FluxoCaixaReceitasProgramado"
                                         Set rstFluxoReceitas = cmdFluxoReceitas.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                         
                                         With rstFluxoReceitas
                                             If .RecordCount > 0 Then .MoveFirst
                                             Do While Not .EOF
                                                    If IsNull(!Nome) Then
                                                       Nome = "NÃO ENCONTRADO NO BANCO DE DADOS"
                                                    Else
                                                       Nome = !Nome
                                                    End If
                                                    CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, DataRegistro, Vencimento, Estabelecimento, SubGrupo, Lancamento, Nota, ValorCredito, Debito, SaldoInicial) " & _
                                                                       "Values (" & EmpresaID & ", '" & Format(!DataCadastro, "dd/mm/yyyy") & "', '" & Format(!DataVencimento, "dd/mm/yyyy") & "', '" & F_ChangerAccentBD(Nome) & "', '" & !SubGrupo & "', " & !ID_Financas & ", '" & !NotaFiscal & "', " & Replace(Replace(!Valor, ".", ""), ",", ".") & ", 0, " & Replace(Replace(axSaldoInicial, ".", ""), ",", ".") & ")"
                                                    .MoveNext
                                             Loop
                                         End With
                                         rstFluxoReceitas.Close
                                         
                                         Set cmdFluxoDespesas.ActiveConnection = CnnConexao
                                             cmdFluxoDespesas.CommandText = "SP_FluxoCaixaDespesasProgramado"
                                         Set rstFluxoDespesas = cmdFluxoDespesas.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                         With rstFluxoDespesas
                                             If .RecordCount > 0 Then .MoveFirst
                                             Do While Not .EOF
                                                    If IsNull(!Nome) Then
                                                       Nome = "NÃO ENCONTRADO NO BANCO DE DADOS"
                                                    Else
                                                       Nome = !Nome
                                                    End If
                                                    CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, DataRegistro, Vencimento, Estabelecimento, SubGrupo, Lancamento, Nota, ValorDebito, Debito, SaldoInicial) " & _
                                                                       "Values (" & EmpresaID & ", '" & Format(!DataCadastro, "dd/mm/yyyy") & "', '" & Format(!DataVencimento, "dd/mm/yyyy") & "', '" & F_ChangerAccentBD(Nome) & "', '" & !SubGrupo & "', " & !ID_Financas & ", '" & !NotaFiscal & "', " & Replace(Replace(!Valor, ".", ""), ",", ".") & ", 1, " & Replace(Replace(axSaldoInicial, ".", ""), ",", ".") & ")"
                                                    .MoveNext
                                             Loop
                                             .Close
                                         End With
                                         
                                         SqlView = "Select * From Temp_Relatorio order by Vencimento, Lancamento "
                                         Set rstFluxoDeCaixa = CreateObject("ADODB.RecordSet")
                                         Set rstFluxoDeCaixa.ActiveConnection = CnnConexao
                                         rstFluxoDeCaixa.Open SqlView, , adOpenKeyset, adCmdTable
                                         With rstFluxoDeCaixa
                                              If .RecordCount > 0 Then .MoveFirst
                                              Let PrimeiroLcto = True
                                              
                                              Do While Not .EOF
                                                 IDBalanco = !ID_Balanco
                                                 If PrimeiroLcto Then
                                                     PrimeiroLcto = False
                                                     axSaldoInicialLcto = axSaldoInicial + !ValorCredito - !ValorDebito
                                                     axSaldoAcumulado = axSaldoInicialLcto
                                                     
                                                     CnnConexao.Execute ("Update Temp_Relatorio set AcumuladoDoDia = " & Replace(Replace(axSaldoInicial, ".", ""), ",", ".") & _
                                                                         " Where ID_Balanco =  " & IDBalanco)
                                                     
                                                 Else
                                                     axSaldoAcumulado = axSaldoAcumulado + !ValorCredito - !ValorDebito
                                                     CnnConexao.Execute ("Update Temp_Relatorio set AcumuladoDoDia = " & Replace(Replace(axSaldoAcumulado, ".", ""), ",", ".") & _
                                                                         " Where ID_Balanco =  " & IDBalanco)
                                                 End If
                                                 'axSaldoAcumulado = axSaldoAcumulado + !ValorCredito - !ValorDebito
                                                 .MoveNext
                                              Loop
                                         End With
                                         
                                         Let TableInToReport = "Temp_Relatorio"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "rptFluxoDeCaixaProgramado.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 
                                 Case "A PAGAR"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0"
                                         If ComEmitirPor.Text = "Vencimento" Then
                                                Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Else
                                                Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         End If
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "Rel_ContasAPagarPor" & ComEmitirPor.Text & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "PAGAS"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}>0"
                                           Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "Rel_ContasPagas.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
               
                                Case "PAGAS POR GRUPO E SUBGRUPO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}>0"
                                         If ComEmitirPor.Text = "Vencimento" Then
                                            Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Else
                                            Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         End If
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_SubGrupo"
                                         Let CrystalStructure = "Rel_ContasPagasPorGrupoESubGrupo" & FormaDoReport & "Por" & ComEmitirPor.Text & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                Case "PAGAS POR FORNECEDOR"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}   and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago} > 0 "
                                         Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         
                                         Let CrystalStructure = "Rel_ContasPagasPorFornecedor.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                 Case "PAGAS E A PAGAR"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} "
                                         Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "Rel_ContasPagasEaPagar.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "PAGAS E A PAGAR POR GRUPO E SUBGRUPO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} "
                                         If ComEmitirPor.Text = "Vencimento" Then
                                                Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                       CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Else
                                                Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                       CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         End If
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_SubGrupo"
                                         Let CrystalStructure = "Rel_ContasPagasEaPagarPorGrupoeSubGrupo" & FormaDoReport & "Por" & ComEmitirPor.Text & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                 Case "A PAGAR POR BANCO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Financas"
                                         Let KeyEstrangeira(1) = "ID_Banco"
                                         Let CrystalStructure = "Rel_ContasAPagarPorBanco" & FormaDoReport & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "A PAGAR POR FORNECEDOR"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0"
                                         If ComEmitirPor.Text = "Vencimento" Then
                                                Let Formula = Formula & " and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Else
                                                Let Formula = Formula & " and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         End If
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "Rel_ContasAPagarPorFornecedorPor" & ComEmitirPor.Text & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                 Case "A PAGAR POR GRUPO E SUBGRUPO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0 "
                                         If ComEmitirPor.Text = "Vencimento" Then
                                                Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Else
                                                Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         End If
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_SubGrupo"
                                         Let CrystalStructure = "Rel_ContasAPagarPorGrupoESubGrupo" & FormaDoReport & "Por" & ComEmitirPor.Text & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "POSIÇÃO DE FORNECEDORES"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}   and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao}"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let CrystalStructure = "Rel_PosicaoDeFornecedores.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                
                                 Case "ORÇAMENTOS POR CLIENTE"
                                         Let Formula = "not {Vendas_Orcamento.FlagExclusao} "
                                         Let Formula = Formula & "and {Vendas_Orcamento.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_Orcamento"
                                         Let KeyEstrangeira(0) = "ID_Orcamento"
                                         Let CrystalStructure = "Rel_OrçamentosPorCliente.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 
                                   Case "CONTROLE DE CHEQUES"
                                         Let Formula = "not {Financeiro_ControleCheques.FlagExclusao} "
                                         Let Formula = Formula & "and {Financeiro_ControleCheques.DataRegistro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                       
                                         Let TableInToReport = "Financeiro_ControleCheques"
                                         Let KeyEstrangeira(0) = "ID_Fornecedor"
                                         Let CrystalStructure = "rptControleDeCheques.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                  Case "CONTROLE DE CHEQUES POR FORNECEDOR"
                                         Let Formula = "not {Financeiro_ControleCheques.FlagExclusao} "
                                         Let Formula = Formula & "and {Financeiro_ControleCheques.DataRegistro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                       
                                         Let TableInToReport = "Financeiro_ControleCheques"
                                         Let KeyEstrangeira(0) = "ID_Fornecedor"
                                         Let CrystalStructure = "rptControleDeChequesPorFornecedor.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                   Case "CHEQUES A PAGAR"
                                         Let Formula = "not {Financeiro_ControleCheques.FlagExclusao} and isnull({Financeiro_ControleCheques.DataPagamento}) "
                                         Let Formula = Formula & "and {Financeiro_ControleCheques.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                       
                                         Let TableInToReport = "Financeiro_ControleCheques"
                                         Let KeyEstrangeira(0) = "ID_Fornecedor"
                                         Let CrystalStructure = "rptChequesAPagar.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                   
                                   Case "CHEQUES A PAGAR POR FORNECEDOR"
                                         Let Formula = "not {Financeiro_ControleCheques.FlagExclusao} and isnull({Financeiro_ControleCheques.DataPagamento}) "
                                         Let Formula = Formula & "and {Financeiro_ControleCheques.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                       
                                         Let TableInToReport = "Financeiro_ControleCheques"
                                         Let KeyEstrangeira(0) = "ID_Fornecedor"
                                         Let CrystalStructure = "rptChequesAPagarPorFornecedor.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                    Case "CHEQUES PAGOS"
                                         Let Formula = "not {Financeiro_ControleCheques.FlagExclusao} and {Financeiro_ControleCheques.ValorPago} > 0 "
                                         Let Formula = Formula & "and {Financeiro_ControleCheques.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_ControleCheques"
                                         Let KeyEstrangeira(0) = "ID_Fornecedor"
                                         Let CrystalStructure = "rptChequesPagos.rpt"
                                    
                                    Case "CHEQUES PAGOS POR FORNECEDOR"
                                         Let Formula = "not {Financeiro_ControleCheques.FlagExclusao} and {Financeiro_ControleCheques.ValorPago} > 0 "
                                         Let Formula = Formula & "and {Financeiro_ControleCheques.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_ControleCheques"
                                         Let KeyEstrangeira(0) = "ID_Fornecedor"
                                         Let CrystalStructure = "rptChequesPagosPorFornecedor.rpt"
                                         
                                     Case "CONTROLE DE CHEQUES RECEBIDOS"
                                         Let Formula = "not {Financeiro_ControleChequesRecebidos.FlagExclusao} "
                                         Let Formula = Formula & "and {Financeiro_ControleChequesRecebidos.DataRegistro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                       
                                         Let TableInToReport = "Financeiro_ControleChequesRecebidos"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = "rptControleDeChequesRecebidos.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                     
                                       Case "CONTROLE DE CHEQUES RECEBIDOS POR CLIENTE"
                                         Let Formula = "not {Financeiro_ControleChequesRecebidos.FlagExclusao} "
                                         Let Formula = Formula & "and {Financeiro_ControleChequesRecebidos.DataRegistro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                       
                                         Let TableInToReport = "Financeiro_ControleChequesRecebidos"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = "rptControleDeChequesRecebidosPorCliente.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                     
                                     Case "RECEITAS"
                                         Let Formula = "not {Temp_Relatorio.FlagExclusao} "
                                         Let TableInToReport = "Temp_Relatorio"
                                         Let KeyEstrangeira(0) = "Mes"
                                         Let CrystalStructure = "rptGraficoDeVendas.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                      Case "AGENDAMENTOS"
                                         Let Formula = "not {Movimento_TelemarketingAgendamento.FlagExclusao} and ({Movimento_TelemarketingAgendamento.DataAviso} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & "))"
                                         Let TableInToReport = "Movimento_TelemarketingAgendamento"
                                         Let KeyEstrangeira(0) = "ID_Operador"
                                         Let CrystalStructure = "Rel_TelemarketingAgendamentos.rpt"
                                         
                                      Case "ESTATISTICAS POR OPERADOR"
                                         Let Formula = "not {Movimento_Telemarketing.FlagExclusao} and ({Movimento_Telemarketing.Data} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & "))"
                                         Let TableInToReport = "Movimento_Telemarketing"
                                         Let KeyEstrangeira(0) = "ID_Operador"
                                         Let CrystalStructure = "Rel_TelemarketingEstatisticasOperador.rpt"
                                         
                                      Case "PRODUTIVIDADE GERAL"
                                         Let Formula = "not {Movimento_Telemarketing.FlagExclusao} and {Movimento_Telemarketing.Resultado} = 'Produtivo' and ({Movimento_Telemarketing.Data} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & "))"
                                         Let TableInToReport = "Movimento_Telemarketing"
                                         Let KeyEstrangeira(0) = "ID_Operador"
                                         Let CrystalStructure = "Rel_TelemarketingRetornosProdutivos.rpt"
                                     Case "IMPRODUTIVIDADE GERAL"
                                         Let Formula = "not {Movimento_Telemarketing.FlagExclusao} and {Movimento_Telemarketing.Resultado} = 'Improdutivo' and ({Movimento_Telemarketing.Data} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & "))"
                                         Let TableInToReport = "Movimento_Telemarketing"
                                         Let KeyEstrangeira(0) = "ID_Operador"
                                         Let CrystalStructure = "Rel_TelemarketingRetornosImprodutivos.rpt"
                                     Case "OCORRENCIAS POR EQUIPAMENTO"
                                         Let Formula = "not {Vendas_CadastroProdutosOcorrencias.FlagExclusao} and ({Vendas_CadastroProdutosOcorrencias.DataOcorrencia} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & "))"
                                         Let TableInToReport = "Vendas_CadastroProdutosOcorrencias"
                                         Let KeyEstrangeira(0) = IIf(ComForma.Text = "Patrimonios", "ID_Patrimonio", "ID_Produto")
                                         Let CrystalStructure = "rptOcorrenciasPatrimonio.rpt"
                                         IniReportEffectDisplayZebrarDetails = False
                                    Case "OCORRENCIAS POR STATUS"
                                         Let Formula = "not {Vendas_CadastroProdutosOcorrencias.FlagExclusao} and ({Vendas_CadastroProdutosOcorrencias.DataOcorrencia} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                            CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & "))"
                                         Let TableInToReport = "Vendas_CadastroProdutosOcorrencias"
                                         Let KeyEstrangeira(0) = "ID_Status"
                                         Let CrystalStructure = "rptOcorrenciasPatrimonioPorStatus.rpt"
                                         IniReportEffectDisplayZebrarDetails = False
                                    Case "ORDEM DE SERVIÇO TERCEIROS POR CLIENTE"
                                         Let Formula = "not {Eventos_OrdemServico.FlagExclusao} and not {Eventos_OrdemServico.FlagOSPropria} and ({Eventos_OrdemServico.DataEmissao} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                            CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & "))"
                                         Let TableInToReport = "Eventos_OrdemServico"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = "rptOSTerceirosPorCliente.rpt"
                                         IniReportEffectDisplayZebrarDetails = False
                                    Case "ORDEM DE SERVIÇO TERCEIROS POR STATUS"
                                         Let Formula = "not {Eventos_OrdemServico.FlagExclusao} and not {Eventos_OrdemServico.FlagOSPropria} and ({Eventos_OrdemServico.DataEmissao} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                            CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & "))"
                                         Let TableInToReport = "Eventos_OrdemServico"
                                         Let KeyEstrangeira(0) = "Status"
                                         Let CrystalStructure = "rptOSTerceirosPorStatus.rpt"
                                         IniReportEffectDisplayZebrarDetails = False
                                    Case "ESTOQUE DE PEÇAS"
                                         Let Formula = "not {Cadastro_Peças.FlagExclusao} "
                                         Let TableInToReport = "Cadastro_Peças"
                                         Let KeyEstrangeira(0) = "ID_Peça"
                                         Let CrystalStructure = "rptPosicaoEstoquePecas.rpt"
                                         IniReportEffectDisplayZebrarDetails = False
                                    Case "ORDEM DE SERVIÇO INTERNA POR PATRIMONIO"
                                         Let Formula = "not {Eventos_OrdemServico.FlagExclusao} and {Eventos_OrdemServico.FlagOSPropria} and "
                                         Formula = Formula & "({Eventos_OrdemServico.DataEmissao} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                            CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & "))"
                                         Let TableInToReport = "Eventos_OrdemServico"
                                         Let KeyEstrangeira(0) = "ID_Patrimonio"
                                         Let CrystalStructure = "rptOSInternaPorPatrimonio.rpt"
                                   Case "ORDEM DE SERVIÇO INTERNA POR STATUS"
                                         Let Formula = "not {Eventos_OrdemServico.FlagExclusao} and {Eventos_OrdemServico.FlagOSPropria} and "
                                         Formula = Formula & "({Eventos_OrdemServico.DataEmissao} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                            CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & "))"
                                         Let TableInToReport = "Eventos_OrdemServico"
                                         Let KeyEstrangeira(0) = "Status"
                                         Let CrystalStructure = "rptOSInternaPorStatus.rpt"
                                     Case "GASTOS POR EQUIPAMENTO"
                                         Let Formula = "not {Eventos_OrdemServico.FlagExclusao} and {Eventos_OrdemServico.FlagOSPropria} and "
                                         Formula = Formula & "({Eventos_OrdemServico.DataEmissao} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                            CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & "))"
                                         Let TableInToReport = "Eventos_OrdemServico"
                                         Let KeyEstrangeira(0) = "ID_Patrimonio"
                                         Let CrystalStructure = "rptOSInternaGastosPatrimonio.rpt"
                                     
                                 Case Else
                                        GoTo GoSSTart
                        End Select
                         S_Message "Configurando Relatório..."
                                    
                       For CountSelecionado = 0 To ListSelecionado.Count - 1
                            Let CountTotal = 0
                            If ListSelecionado(CountSelecionado).List(0) <> vbNullString Then
                               If Right$(Formula, 3) <> "and" Then Let Formula = Formula & " and ({"
                               If Trim(ListSelecionado(CountSelecionado).List(CountSelecionado)) = "TODOS..." Then Exit For
                                   For CountTotal = 0 To ListSelecionado(CountSelecionado).ListCount - 1
                                        If ListSelecionado(CountSelecionado).ItemData(CountTotal) > 0 Then
                                           'If UCase(aSearch) = "MOVIMENTAÇÃO DE EQUIPAMENTOS" And InStr(1, UCase(aSearch), "PATRIMÔNIOS") Then
                                           If (UCase(aSearch) = "MOVIMENTAÇÃO DE EQUIPAMENTOS" And UCase(ComForma.Text) = "PATRIMONIOS") Or UCase(aSearch) = "ORDEM DE SERVIÇO TERCEIROS POR STATUS" _
                                              Or UCase(aSearch) = "ORDEM DE SERVIÇO INTERNA POR STATUS" Or ComForma.Text = "Por Usuario" Then
                                              
                                                Let Formula = Formula & TableInToReport & "." & KeyEstrangeira(CountSelecionado) & "}= '" & ListSelecionado(CountSelecionado).List(CountTotal) & "' or {"
                                           Else
                                                Let Formula = Formula & TableInToReport & "." & KeyEstrangeira(CountSelecionado) & "}=" & ListSelecionado(CountSelecionado).ItemData(CountTotal) & " or {"
                                           End If
                                        End If
                                   Next
                                   If Trim(Formula) <> vbNullString Then
                                       If Right(Formula, 1) = "{" Then
                                          Let Formula = Trim(Left$(Formula, Len(Formula) - 2)) & " "
                                       Else
                                           Let Formula = Trim(Left$(Formula, Len(Formula) - 4)) & " and "
                                       End If
                                    End If
                                If Trim(ListSelecionado(CountSelecionado).List(CountSelecionado)) <> "TODOS..." Then
                                   If Trim(Formula) <> vbNullString Then Let Formula = Trim(Left$(Formula, Len(Formula) - 4)) & ")"
                                Else
                                   If Trim(Formula) <> vbNullString Then Let Formula = Trim(Left$(Formula, Len(Formula) - 6))
                                End If
                            End If
                        Next
                        If Trim(Formula) <> vbNullString Then
                           If Right(Formula, 1) = "{" Then Let Formula = Trim(Left$(Formula, Len(Formula) - 2)) & " "
                           If Right(Formula, 5) = " and " Then Let Formula = Trim(Left$(Formula, Len(Formula) - 4))
                        End If

        S_Message "Verifica o path..."
                        If Dir(IniPathStructureReport & CrystalStructure) = vbNullString Then
                           S_ErroBox "Relatório não encontrado...", _
                                     "Não foi encontrado o relatório no path -> " & IniPathStructureReport, _
                                     "Falha no relatório..."
                           GoTo GoSSTart
                        End If

        S_Message "Reiniciar opções"
                        mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                        mcroundbuttonReport(1).Visible = True
        
        On Error GoTo ErrorReport
        
        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & CrystalStructure)
                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

        S_Message "Parametros redefinidos pelo sistema..."
                        S_ToolsIimpression

        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = Formula
                        
                        If FlagOrderByReport Then
                            Set crxDataBaseField = pCrystalReport.Database.Tables.Item(1).Fields.GetItemByName(ComOrdem.Text)
                            pCrystalReport.RecordSortFields.Item(1).Field = crxDataBaseField
                            pCrystalReport.RecordSortFields.Item(1).SortDirection = crAscendingOrder
                        End If

        S_Message "Disparando o Relatório"
                        If FlagWheelFoot Then
                           If AxObservacao <> vbNullString Then
                                pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & AxObservacao & "'"
                           Else
                                pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & IniReportParameterObservation & "'"
                           End If
                           pCrystalReport.FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", vbNullString)
                           pCrystalReport.FormulaFields.GetItemByName("FlagImagem").Text = IIf(IniReportEffectDisplayLogotipo, "'True'", vbNullString)
                        End If
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        ToolsIimpression.ZOrder
                        
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing
                        
                         S_EndOFMessage
        
        
        Exit Sub

GoSSTart:
         S_EndOFMessage
        TreeViewReport.SetFocus
        S_EndOFMessage
        S_ErroBox "Falta de informação no banco de dados para gerar o Relatorio.", _
                  "Entre em contato com o Suporte.", _
                  "Validação de Campos."
        
ErrorReport:
        S_EndOFMessage
End Sub

Private Sub SLoadListCustomers(argNumberList As Integer)
        Dim CountForBar As Integer

        S_Message "Carregando Listas..."
                        With rstReport
                               If .RecordCount > 0 Then .MoveLast: .MoveFirst
                                   ListEscolher(0).Clear
                                   ListSelecionado(0).Clear
 
                                   If .RecordCount = 0 Then Exit Sub
                                   Let CountForBar = 0
                                   ListEscolher(0).AddItem " TODOS..."
                                   Do While Not .EOF
                                            'If TreeViewReport.Nodes.Count = 0 Then Exit Do
                                             ListEscolher(0).AddItem .Fields(Val(pToReportOption(0, 1)))
                                             ListEscolher(0).ItemData(ListEscolher(0).NewIndex) = .Fields(0)
                                             .MoveNext
                                   Loop
                          End With
                          ListEscolher(0).OLEDropMode = 1
        S_EndOFMessage
End Sub

Private Sub SNos()

             Dim rstConfiguracaoFaturamento As New ADODB.Recordset
             Dim sqlConfiguracaoFaturamento As String
             Dim FlagControleSeries As Boolean
             
             Let sqlConfiguracaoFaturamento = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                              "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
        
             Set rstConfiguracaoFaturamento = CreateObject("ADODB.RecordSet")
             Set rstConfiguracaoFaturamento.ActiveConnection = CnnConexao
                 rstConfiguracaoFaturamento.Open sqlConfiguracaoFaturamento, , adOpenKeyset, adCmdTable
             With rstConfiguracaoFaturamento
                   If .RecordCount > 0 Then
                      .MoveLast: .MoveFirst
                      FlagControleSeries = !FlagControleSerieFaturas
                   End If
            End With
            
        S_Message "Carregando a árvore..."
                TreeViewReport.Nodes.Clear
                Set TreeViewReport.ImageList = imageReport

                If Trim(pToReportOption(0, 1)) = vbNullString Then
                    'Criando root
                    Set Nos = TreeViewReport.Nodes.Add(, , , "Empresas", "iRelatorio"): Nos.Tag = "Empresas"
                    Set Nos = TreeViewReport.Nodes.Add(, , , "Clientes", "iRelatorio"): Nos.Tag = "Clientes"
                Else
                   Select Case pToReportOption(0, 0)
                          Case "ContasAReceber"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Contas a Receber]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "A Receber", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "A Receber por Banco", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "A Receber por Cliente", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "A Receber por Grupo e SubGrupo", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "A Receber e Recebidas", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Caixa Diario", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Recebidas", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Recebidas por Banco", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Recebidas por Cliente", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Recebidas por Grupo e SubGrupo", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Relação de Cobrança", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Relação de Faturamento", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Relação de Faturamento por Grupo e SubGrupo", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Posição de Clientes", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Fluxo de Caixa Realizado", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Fluxo de Caixa Programado", "iListagem")
                                 
                          Case "Recebimentos"
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Recebidas", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Recebidas por Cliente", "iListagem")
                          
                          Case "ContasAPagar"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Contas a Pagar]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "A Pagar", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "A Pagar por Fornecedor", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "A Pagar por Grupo e SubGrupo", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pagas", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pagas e a Pagar", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pagas por Grupo e SubGrupo", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pagas por Fornecedor", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Posição de Fornecedores", "iListagem")
                                                                  
                                 
                          Case "Graficos"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Graficos]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Receitas", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Rentabilidade", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Lucratividade", "iListagem")
                                'Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Fluxo de Caixa Projetado", "iListagem")
                                 
                         Case "Pedidos"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Pedidos]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pedidos", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pedidos por Cliente", "iListagem")
                         
                         Case "Gerencial"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Gerencial]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Contratos Emitidos", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Contratos por Vencimento", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Contratos por Cliente", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Contratos Encerrados", "iListagem")
                                'Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Contratos Renovados", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Contratos Não Faturados", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Contratos com SubLocação", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Comissão de Vendedores", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Curva ABC de Clientes", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Curva ABC de Equipamentos", "iListagem")
                                 'Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Clientes Inativos", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Posição de Estoque", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Posição de Estoque - Acessórios", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Estoque Valorizado", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Equipamentos Locados", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Equipamentos Locados Por Cliente", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Equipamentos Locados Por Obra", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Equipamentos Disponiveis", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Equipamentos Disponiveis e Locados", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Equipamentos Devolvidos Parcialmente", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Acessorios Locados Por Obra", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Historico de locação por cliente", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Movimentação de Equipamentos", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Rentabilidade por Equipamento", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Rentabilidade por Acessorio", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Relação de Orçamentos", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Relação de Notas Fiscais", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Relação de Faturas", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Relação de Faturas Canceladas", "iListagem")
                                 If FlagControleSeries Then Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Relação de Faturas Contabilidade", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Relação de Fretes", "iListagem")
                                 
                       Case "Ocorrências"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Ocorrencias]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Ocorrencias Por Equipamento", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Ocorrencias Por Status", "iListagem")
                        Case "Manutenção"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Manutenção]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Ordem de Serviço Terceiros por Cliente", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Ordem de Serviço Terceiros Por Status", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Estoque de Peças", "iListagem")
                                'Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Movimentação de Peças", "iListagem")
                                'Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pedidos de Compra", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Ordem de Serviço Interna por Patrimonio", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Ordem de Serviço Interna Por Status", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Gastos Por Equipamento", "iListagem")
                                 
                        Case "ControleChequesEmitidos"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Controle de Cheques Emitidos]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Controle de Cheques", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Controle de Cheques por Fornecedor", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Cheques a Pagar", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Cheques a Pagar por Fornecedor", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Cheques Pagos", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Cheques Pagos por Fornecedor", "iListagem")
                        Case "ControleChequesRecebidos"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Controle de Cheques Recebidos]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Controle de Cheques Recebidos", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Controle de Cheques Recebidos por Cliente", "iListagem")
                        Case "Telemarketing"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Telemarketing]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Agendamentos", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Estatisticas por Operador", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Produtividade Geral", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Improdutividade Geral", "iListagem")
                         Case "PDV_Produtos"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Codigo De Barra]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Etiquetas de Codigo de Barra", "iListagem")
                End Select
                End If
                Nos.Expanded = True
                nodx.EnsureVisible
                TreeViewReport.Sorted = True

        S_EndOFMessage
End Sub

Private Sub actDateBegin_GotFocus()
        If IniToShowDatesAutomatic Then actDateBegin.Text = Date
        actDateBegin.SelLength = Len(actDateBegin.Text)
        actDateBegin.BackColor = IniColorGoFocus
End Sub

Private Sub actDateBegin_KeyPress(KeyAscii As Integer)
        On Error GoTo errGoToDateBegin
        If KeyAscii = vbKeyReturn Then actDateEndBegin.SetFocus
        Exit Sub
errGoToDateBegin:
        S_EndOFMessage
End Sub

Private Sub actDateBegin_LostFocus()
        actDateBegin.BackColor = IniColorLostFocus
End Sub

Private Sub actDateEndBegin_GotFocus()
        If IniToShowDatesAutomatic Then actDateEndBegin.Text = Date
        actDateEndBegin.SelLength = Len(actDateEndBegin.Text)
        actDateEndBegin.BackColor = IniColorGoFocus
End Sub

Private Sub actDateEndBegin_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SStart mcroundbuttonTitulo.Caption
End Sub

Private Sub actDateEndBegin_LostFocus()
        actDateEndBegin.BackColor = IniColorLostFocus
End Sub

Private Sub ComForma_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Or KeyAscii = vbKeyTab Then txtBusca(0).SetFocus
End Sub

Private Sub ComForma_LostFocus()
        Select Case ComForma
               Case "Equipamentos Codigo"
                    FRecarregaList "EquipamentosCodigo"
               Case "Patrimonios"
                    FRecarregaList "Patrimonios"
               Case "Por Usuario"
                    FRecarregaList "Usuarios"
               Case "Por Vendedor"
                    FRecarregaList "Vendedores"
        End Select
'        If ComForma.Text = "Equipamentos Codigo" Then
'           FRecarregaList "EquipamentosCodigo"
'        End If
'        If ComForma.Text = "Patrimonios" Then
'           FRecarregaList "Patrimonios"
'        End If
        
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub mcroundbuttonReport_Click(Index As Integer)
        If mcroundbuttonTitulo.Caption = "" Then Exit Sub
       
        'If mcroundbuttonReport(Index).Caption = "Iniciar" Then
           SStart mcroundbuttonTitulo.Caption
           Exit Sub
        'Else
        '      mcroundbuttonReport(Index).Caption = "Iniciar": SButtonIcon "Iniciar"
        '      ListEscolher(0).SetFocus
        'End If
               
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
                 Case vbKeyF4
                         SStart mcroundbuttonTitulo.Caption
                 Case vbKeyF6
                        If FlagNavegarEntreLists Then
                           ListEscolher(0).SetFocus
                           If ListEscolher(0).ListCount > 0 Then ListEscolher(0).ListIndex = 0
                           Let FlagNavegarEntreLists = False
                        Else
                           ListSelecionado(0).SetFocus
                           If ListSelecionado(0).ListCount > 0 Then ListSelecionado(0).ListIndex = 0
                           Let FlagNavegarEntreLists = True
                       End If
                 Case vbKeyF8
                        SToNew
                 Case vbKeyEscape
                        SToExit
                 Case vbKeyInsert
                         If FlagNavegarEntreBusca Then
                            ListEscolher(0).SetFocus
                            Let FlagNavegarEntreBusca = False
                         Else
                             txtBusca(0).SetFocus
                             Let FlagNavegarEntreBusca = True
                         End If
                 Case vbKeyControl
                           mcroundbuttonReport(0).Caption = "Avançar": SButtonIcon "Avancar"
                           ListEscolher(0).SetFocus
        End Select
End Sub

Private Sub Form_Load()
       
       On Error GoTo errGoForm_Load
        
      S_Message "Inicionando janela de Relatórios..."
        
        Dim CountForArray As Integer
        Dim CountFor As Integer
        Dim CountSSTab As Integer
        Dim TablesDB As New ADOX.Table
        Dim ColumnFields As New ADOX.Column

        S_Message "Inicionando janela de Relatórios..."
                        S_CentralizaWin HBSLoc, Me, 800
                        S_BackColor Me
                        Me.Caption = Me.Caption & " - " & pAtivarRelatorio
                        Show
                        Me.Top = 60

        S_Message "Trava as abas..."
                        'configuração do botão
                        mcroundbuttonReport(1).Visible = True
                        mcroundbuttonReport(0).Enabled = False
                        mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                        
                        SCombos
                        
                        'configuração da datas
                        actDateBegin.Text = "01/01/" & Right(Date, 4)
                        actDateEndBegin.Text = Date
                        
        S_Message "Abrindo Abas..."
                        ListEscolher(CountSSTab).Visible = False
                        ListSelecionado(CountSSTab).Visible = False
                        LabelEscolher(CountSSTab).Visible = False
                        LabelSelecionado(CountSSTab).Visible = False
                        txtBusca(CountSSTab).Visible = False
                        mcroundbuttonReport(0).Enabled = False

        S_Message "Criando árvores de Listagens..."
                        Set TreeViewReport.ImageList = imageReport
                        SNos
                        TreeViewReport.SetFocus
errGoForm_Load:
        S_EndOFMessage
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        Let pAtivarRelatorio = vbNullString
        rstReport.Close
End Sub


Private Sub ListEscolher_KeyPress(Index As Integer, KeyAscii As Integer)
        Dim CountItem As Integer

        If KeyAscii = vbKeyReturn Then
           With ListEscolher(Index)
                  If Trim(.Text) <> vbNullString Then
                     If .Text = "TODOS..." Then
                        
                        If ListSelecionado(Index).ListCount > 0 Then
                            For CountItem = 1 To ListSelecionado(Index).ListCount
                                 ListEscolher(Index).AddItem .List(CountItem)
                                 ListEscolher(Index).ItemData(ListEscolher(Index).NewIndex) = .ItemData(CountItem)
                                 ListSelecionado(Index).RemoveItem 0
                                 
                             Next
                             
                        End If
                        If ListSelecionado(Index).ListCount = 0 Or Trim(ListSelecionado(Index).Text) <> "TODOS..." Then
                           ListSelecionado(Index).AddItem "TODOS..."
                         End If
                        'If ListSelecionado.Item.Text <> "TODOS..." Then ListSelecionado(Index).AddItem "TODOS..."
                         For CountItem = 1 To .ListCount - 1
                              ListSelecionado(Index).AddItem .List(CountItem)
                              ListSelecionado(Index).ItemData(ListSelecionado(Index).NewIndex) = .ItemData(CountItem)

                         Next
                         Let CountItem = 1
                         Do While CountItem < .ListCount - 1
                                      Let CountItem = CountItem + 1
                         Loop
                         .Clear
                     Else
                         ListSelecionado(Index).AddItem .Text
                         ListSelecionado(Index).ItemData(ListSelecionado(Index).NewIndex) = .ItemData(.ListIndex)
                         If Not .ListIndex Then .RemoveItem .ListIndex
                     End If
                  End If
           End With
       End If
End Sub

Private Sub ListEscolher_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
          ListEscolher(Index).OLEDrag
End Sub

Private Sub ListEscolher_OLEDragDrop(Index As Integer, data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
        Dim strList As String
        Dim CountItem As Integer

        If Not data.GetFormat(vbCFText) Then GoTo GoListEscolher_OleDragDop
        strList = data.GetData(vbCFText)
        
        With ListEscolher(Index)
               If Not strList = .Text Then
                  If strList = "TODOS..." Then
                     If .ListCount = 0 Then .AddItem "TODOS..."
                     For CountItem = 1 To ListSelecionado(CountItem).ListCount - 1
                          If Trim(ListSelecionado(Index).List(CountItem)) <> "TODOS..." Then
                             .AddItem ListSelecionado(Index).List(CountItem)
                             .ItemData(.NewIndex) = ListSelecionado(Index).ItemData(CountItem)
                          End If
                     Next
                     Let CountItem = 1
                     Do While CountItem < ListSelecionado(Index).ListCount
                                  If Trim(ListSelecionado(Index).List(CountItem)) = "TODOS..." Then
                                     ListSelecionado(Index).ListIndex = CountItem
                                     ListSelecionado(Index).RemoveItem ListSelecionado(Index).ListIndex
                                  Else
                                     ListSelecionado(Index).ListIndex = CountItem
                                     ListSelecionado(Index).RemoveItem ListSelecionado(Index).ListIndex
                                     CountItem = 0
                                  End If
                                  ListSelecionado(Index).RemoveItem 0
                                  Let CountItem = CountItem + 1
                                  .ListIndex = 1
                       Loop
                    Else
                        .AddItem strList
                        .ItemData(.NewIndex) = ListSelecionado(Index).ItemData(ListSelecionado(Index).ListIndex)
                        If Not ListSelecionado(Index).ListIndex Then ListSelecionado(Index).RemoveItem ListSelecionado(Index).ListIndex
                    End If
                 End If
        End With

GoListEscolher_OleDragDop:
                        S_EndOFMessage
End Sub

Private Sub ListEscolher_OLEStartDrag(Index As Integer, data As DataObject, AllowedEffects As Long)
          AllowedEffects = vbDropEffectMove
          data.SetData ListEscolher(Index)
End Sub

Private Sub ListSelecionado_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
          ListSelecionado(Index).OLEDrag
End Sub

Private Sub ListSelecionado_OLEDragDrop(Index As Integer, data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
        Dim strList As String
        Dim CountItem As Integer

        If Not data.GetFormat(vbCFText) Then Exit Sub
        strList = data.GetData(vbCFText)
        
        With ListSelecionado(Index)
               If Not strList = .Text Then
                 If strList = " TODOS..." Then
                    If .ListCount = 0 Then .AddItem " TODOS..."
                    For CountItem = 1 To ListEscolher(Index).ListCount - 1
                         If ListEscolher(Index).List(CountItem) <> "TODOS..." Then
                            .AddItem ListEscolher(Index).List(CountItem)
                            .ItemData(.NewIndex) = ListEscolher(Index).ItemData(CountItem)
                          End If
                     Next
                     Let CountItem = 0
                     Do While CountItem < ListEscolher(Index).ListCount - 1
                                  If ListEscolher(Index).List(CountItem) = " TODOS..." Then
                                     ListEscolher(Index).ListIndex = CountItem
                                     ListEscolher(Index).RemoveItem ListEscolher(Index).ListIndex
                                  Else
                                      ListEscolher(Index).ListIndex = CountItem
                                      ListEscolher(Index).RemoveItem ListEscolher(Index).ListIndex
                                      CountItem = 0
                                  End If
                                  ListEscolher(Index).RemoveItem 0
                                  Let CountItem = CountItem + 1
                                  .ListIndex = 1
                      Loop
                      ListEscolher(Index).Clear
                      
                 Else
                     .AddItem strList
                     .ItemData(.NewIndex) = ListEscolher(Index).ItemData(ListEscolher(Index).ListIndex)
                     If Not ListEscolher(Index).ListIndex Then ListEscolher(Index).RemoveItem ListEscolher(Index).ListIndex
                 End If
             End If
        End With

End Sub

Private Sub ListSelecionado_OLEStartDrag(Index As Integer, data As DataObject, AllowedEffects As Long)
        AllowedEffects = vbDropEffectMove
        data.SetData ListSelecionado(Index)
End Sub

Private Sub TextBusca_DragOver(Source As Control, X As Single, Y As Single, State As Integer)
          Select Case State
                   Case 0: Source.MousePointer = 12
                   Case 1: Source.MousePointer = 0
          End Select
End Sub

Private Sub tooButtom_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyReport": mcroundbuttonReport(0).Enabled = True
        End Select
End Sub

Private Sub mcroundbuttonSair_Click()
        Unload Me
End Sub

Private Sub TreeViewReport_GotFocus()
           mcroundbuttonReport(0).Enabled = False
End Sub

Private Sub TreeViewReport_KeyPress(KeyAscii As Integer)
        
        If KeyAscii = vbKeyReturn Then
           Select Case mcroundbuttonTitulo.Caption
                    Case "Empresas": Let CrystalStructure = "Lis_Empresas"
                    Case "Clientes": Let CrystalStructure = "Lis_Clientes"
                    Case "Clientes por Representante": Let CrystalStructure = "Lis_ClientesRepresentante"
                    Case "Fornecedor": Let CrystalStructure = "Lis_Fornecedor"
                    Case "Grupos": Let CrystalStructure = "Lis_Grupos"
                    Case "Grupos e SubGrupos": Let CrystalStructure = "Lis_GruposSubGrupos"
                    Case "Agencia": Let CrystalStructure = "Lis_Agencia"
                    Case "Agencia e Conta": Let CrystalStructure = "Lis_AgenciaEConta"
           End Select
           
           ListEscolher(0).SetFocus
           mcroundbuttonReport(0).Enabled = True
        End If
End Sub

Private Sub TreeViewReport_NodeClick(ByVal Node As MSComctlLib.Node)
          On Error Resume Next
          Dim FlagON As Boolean
          Dim CountForAbas As Integer
               ListEscolher(CountForAbas).Visible = False
               ListSelecionado(CountForAbas).Visible = False
               LabelEscolher(CountForAbas).Visible = False
               LabelSelecionado(CountForAbas).Visible = False
               txtBusca(CountForAbas).Visible = False
          SCombos
          
          FrameVctoOuEmissao.Visible = False
          FrameModeList.Visible = False
          FrameOrderBy.Visible = False
          FrameSaldoInicial.Visible = False
          
          Let FlagON = True
          ListEscolher(0).Visible = True
          ListSelecionado(0).Visible = True
          LabelEscolher(0).Visible = True
          LabelSelecionado(0).Visible = True
          txtBusca(0).Visible = True
          mcroundbuttonTitulo.Caption = Node
          mcroundbuttonReport(0).Caption = "Avançar": SButtonIcon "Iniciar"

          'Libera somente as abas permitidas
           Select Case Node
            
                   Case "Contratos Emitidos"
                           If Not F_Password(IDUsuario, "Opcoes_41") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameModeList.Visible = True
                           With ComForma
                                 .Clear
                                 .AddItem "Todos"
                                 .AddItem "Locações"
                                 .AddItem "Não Renovados"
                                 .AddItem "Renovações"
                                 .AddItem "Cancelados"
                                 .AddItem "Por Usuario"
                                 .AddItem "Por Vendedor"
                                 .Text = "Todos"
                            End With
                            FrameVctoOuEmissao.Visible = False
                            FRecarregaList "Clientes"
                            mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "Contratos por Vencimento"
                           If Not F_Password(IDUsuario, "Opcoes_42") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                         
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                          
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "Contratos por Cliente"
                           If Not F_Password(IDUsuario, "Opcoes_43") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameModeList.Visible = True
                           FrameVctoOuEmissao.Visible = False
                           FrameOrcamentos.Visible = True
                           With comStatus
                                .Clear
                                .AddItem "Todos"
                                .AddItem "Abertos"
                                .AddItem "Encerrados"
                                .Text = "Todos"
                           End With
                           FRecarregaList "Clientes"
                   Case "Contratos Encerrados"
                           If Not F_Password(IDUsuario, "Opcoes_45") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                        
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                   Case "Contratos Renovados"
                           If Not F_Password(IDUsuario, "Opcoes_45") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                          
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                   Case "Contratos Não Faturados"
                           If Not F_Password(IDUsuario, "Opcoes_46") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                   Case "Contratos com SubLocação"
                           If Not F_Password(IDUsuario, "Opcoes_47") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                          
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                   Case "Posição de Estoque"
                           If Not F_Password(IDUsuario, "Opcoes_51") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                         
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Equipamentos"
                   Case "Posição de Estoque - Acessórios"
                           FRecarregaList "Acessorios"
                   Case "Estoque Valorizado"
                         FRecarregaList "Equipamentos"
                   Case "Equipamentos Locados"
                           If Not F_Password(IDUsuario, "Opcoes_52") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                                                   
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "EquipamentosCodigo"
                   Case "Equipamentos Locados Por Cliente"
                           If Not F_Password(IDUsuario, "Opcoes_53") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                   Case "Acessorios Locados Por Obra"
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Obras"
                   Case "Equipamentos Locados Por Obra"
                           If Not F_Password(IDUsuario, "Opcoes_54") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                          
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Obras"
                   Case "Equipamentos Disponiveis"
                           If Not F_Password(IDUsuario, "Opcoes_55") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "EquipamentosCodigo"
                   Case "Equipamentos Disponiveis e Locados"
                           If Not F_Password(IDUsuario, "Opcoes_56") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "EquipamentosCodigo"
                   Case "Equipamentos Devolvidos Parcialmente"
                           If Not F_Password(IDUsuario, "Opcoes_57") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                                                  
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                   Case "Movimentação de Equipamentos"
                           If Not F_Password(IDUsuario, "Opcoes_59") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameModeList.Visible = True
                           With ComForma
                                .Clear
                                .AddItem "Equipamentos Codigo"
                                .AddItem "Patrimonios"
                                .Text = "Equipamentos Codigo"
                           End With
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "EquipamentosCodigo"
                          
                   Case "Rentabilidade por Equipamento"
                           If Not F_Password(IDUsuario, "Opcoes_59") Then
                               MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                               Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "EquipamentosCodigo"
                   Case "Rentabilidade por Acessorio"
                          FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Acessorios"
                   Case "Historico de locação por cliente"
                          If Not F_Password(IDUsuario, "Opcoes_58") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                          
                           
                   Case "Relação de Orçamentos"
                          If Not F_Password(IDUsuario, "Opcoes_60") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameOrcamentos.Visible = True
                           FRecarregaList "Vendedores"
                  Case "Relação de Notas Fiscais"
                          If Not F_Password(IDUsuario, "Opcoes_60") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                  Case "Relação de Faturas"
                           If Not F_Password(IDUsuario, "Opcoes_60") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                   Case "Relação de Faturas Canceladas"
                           If Not F_Password(IDUsuario, "Opcoes_60") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                   
                   Case "Relação de Faturas Contabilidade"
                           If Not F_Password(IDUsuario, "Opcoes_60") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                   
                   Case "Relação de Fretes"
                           If Not F_Password(IDUsuario, "Opcoes_61") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                   Case "Comissão de Vendedores"
                           If Not F_Password(IDUsuario, "Opcoes_48") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If

                           FrameModeList.Visible = True
                           With ComForma
                                .Clear
                                .AddItem "Faturas Recebidas"
                                .AddItem "Faturas a Receber"
                                .Text = "Faturas Recebidas"
                           End With
                           FRecarregaList "Vendedores"
                   Case "Curva ABC de Clientes"
                           If Not F_Password(IDUsuario, "Opcoes_49") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FRecarregaList "Clientes"
                   Case "Curva ABC de Equipamentos"
                           If Not F_Password(IDUsuario, "Opcoes_50") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FRecarregaList "EquipamentosCodigo"
                          
                   Case "Clientes Inativos"
                       FrameSaldoInicial.Visible = True
                       FrameSaldoInicial.Caption = "Não locam a quantos dias"
                       TxtSaldoInicial.Text = 60
                       
                   Case "A Receber"
                           If Not F_Password(IDUsuario, "Opcoes_66") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = True
                           FRecarregaList "Clientes"
                           
                   Case "Relação de Faturamento"
                           If Not F_Password(IDUsuario, "Opcoes_75") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                   Case "Relação de Cobrança"
                           If Not F_Password(IDUsuario, "Opcoes_74") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "Clientes"
                   
                   Case "Relação de Faturamento por Grupo e SubGrupo"
                           If Not F_Password(IDUsuario, "Opcoes_76") Then
                               MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                               Exit Sub
                           End If
                   
                           Let FlagON = True
                           FrameModeList.Visible = True
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "SubGrupo"
                          
                           
                   Case "A Receber por Banco"
                           If Not F_Password(IDUsuario, "Opcoes_67") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           ListSelecionado(1).Visible = True
                           FRecarregaList "Bancos"
                           
                   Case "A Receber por Cliente"
                           If Not F_Password(IDUsuario, "Opcoes_68") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FRecarregaList "Clientes"
                           
                   Case "A Receber por Grupo e SubGrupo"
                           If Not F_Password(IDUsuario, "Opcoes_69") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameModeList.Visible = True
                           ListSelecionado(1).Visible = True
                           FRecarregaList "SubGrupo"
                   Case "Caixa Diario"
                           If Not F_Password(IDUsuario, "Opcoes_69") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           
                   Case "Posição de Clientes"
                           If Not F_Password(IDUsuario, "Opcoes_77") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FRecarregaList "Clientes"
                           
                    Case "Recebidas"
                           If Not F_Password(IDUsuario, "Opcoes_70") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           
                           
                   Case "Recebidas por Banco"
                           If Not F_Password(IDUsuario, "Opcoes_71") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FRecarregaList "Bancos"
                    Case "Recebidas por Cliente"
                           If Not F_Password(IDUsuario, "Opcoes_72") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FRecarregaList "Clientes"
                           
                   Case "Recebidas por Grupo e SubGrupo"
                           If Not F_Password(IDUsuario, "Opcoes_73") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameModeList.Visible = True
                           FRecarregaList "SubGrupo"
                   Case "A Receber e Recebidas"
                           FRecarregaList "Clientes"
                   Case "Fluxo de Caixa Realizado"
                          If Not F_Password(IDUsuario, "Opcoes_78") Then
                               MsgAcessoNegado
                               mcroundbuttonTitulo.Caption = vbNullString
                               Exit Sub
                           End If
            
                           FrameSaldoInicial.Visible = True
                           ListEscolher(0).Visible = True
                           TxtSaldoInicial.SetFocus
                          
                           
                   Case "Fluxo de Caixa Programado"
                            If Not F_Password(IDUsuario, "Opcoes_79") Then
                                MsgAcessoNegado
                               mcroundbuttonTitulo.Caption = vbNullString
                               Exit Sub
                           End If
                           FrameSaldoInicial.Visible = True
                           ListEscolher(0).Visible = True
                           TxtSaldoInicial.SetFocus
                           
                   Case "Pagas"
                           If Not F_Password(IDUsuario, "Opcoes_84") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FRecarregaList "Fornecedores"
                           
                     Case "Pagas e a Pagar"
                           FRecarregaList "Fornecedores"
                           
                     Case "Pagas por Grupo e SubGrupo"
                          If Not F_Password(IDUsuario, "Opcoes_86") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
       
                           Let FlagON = True
                          
                           'ListSelecionado(1).Visible = True
                           FrameModeList.Visible = True
                           FrameVctoOuEmissao.Visible = False
                           
                           FRecarregaList "SubGrupo"
                     Case "Pagas por Fornecedor"
                           If Not F_Password(IDUsuario, "Opcoes_87") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FRecarregaList "Fornecedores"
                   Case "A Pagar"
                          If Not F_Password(IDUsuario, "Opcoes_80") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FrameVctoOuEmissao.Visible = True
                           ListEscolher(0).Clear
                           FRecarregaList "Fornecedores"
                   Case "A Pagar por Banco"
                           If Not F_Password(IDUsuario, "Opcoes_81") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           
                           ListSelecionado(1).Visible = True
                           txtBusca(1).Visible = True
                   Case "A Pagar por Fornecedor"
                          If Not F_Password(IDUsuario, "Opcoes_82") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           Let FlagON = True
                           
                           FrameVctoOuEmissao.Visible = True
                           FRecarregaList "Fornecedores"
                          
                           
                   Case "A Pagar por Grupo e SubGrupo"
                           If Not F_Password(IDUsuario, "Opcoes_83") Then
                               MsgAcessoNegado
                               mcroundbuttonTitulo.Caption = vbNullString
                               Exit Sub
                           End If
                           FrameModeList.Visible = True
                           FRecarregaList "SubGrupo"
                           
                  Case "Posição de Fornecedores"
                          If Not F_Password(IDUsuario, "Opcoes_88") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FRecarregaList "Fornecedores"
                           
                  Case "Pedidos"
                           FRecarregaList "ContasAReceber"
                           
                  Case "Pedidos Por Cliente"
                           FrameModeList.Visible = True
                           FRecarregaList "ContasAReceber"
                  Case "Controle de Cheques"
                           FRecarregaList "Fornecedores"
                   Case "Controle de Cheques por Fornecedor"
                           Let FlagON = True
                           FRecarregaList "Fornecedores"
                    Case "Cheques a Pagar"
                           FRecarregaList "Fornecedores"
                    Case "Cheques a Pagar por Fornecedor"
                           FRecarregaList "Fornecedores"
                     Case "Cheques Pagos"
                           FRecarregaList "Fornecedores"
                     Case "Cheques Pagos por Fornecedor"
                           FRecarregaList "Fornecedores"
                    Case "Controle de Cheques Recebidos"
                           FRecarregaList "Clientes"
                    Case "Controle de Cheques Recebidos por Cliente"
                           FRecarregaList "Clientes"
                    Case "Receitas"
                           FrameQuantidade.Visible = False
                           FRecarregaList "Graficos"
                      Case "Lucratividade"
                           FrameQuantidade.Visible = False
                           FRecarregaList "Graficos"
                       Case "Fluxo de Caixa Projetado"
                           FrameQuantidade.Visible = False
                           FRecarregaList "Graficos"
                   Case "Agendamentos"
                           If Not F_Password(IDUsuario, "Opcoes_89") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FRecarregaList "Vendedores"
                    Case "Estatisticas por Operador"
                           If Not F_Password(IDUsuario, "Opcoes_90") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FRecarregaList "Vendedores"
                           
                    Case "Produtividade Geral"
                           If Not F_Password(IDUsuario, "Opcoes_91") Then
                                MsgAcessoNegado
                                mcroundbuttonTitulo.Caption = vbNullString
                                Exit Sub
                           End If
                           FRecarregaList "Vendedores"
                          
                    Case "Improdutividade Geral"
                           If Not F_Password(IDUsuario, "Opcoes_92") Then
                                MsgAcessoNegado
                               mcroundbuttonTitulo.Caption = vbNullString
                               Exit Sub
                           End If
                           FRecarregaList "Vendedores"
                     Case "Ocorrencias Por Equipamento"
                            FRecarregaList "EquipamentosCodigo"
                            FrameModeList.Visible = True
                            With ComForma
                                .Clear
                                .AddItem "Equipamentos Codigo"
                                .AddItem "Patrimonios"
                                .Text = "Equipamentos Codigo"
                           End With
                           FrameVctoOuEmissao.Visible = False
                           FRecarregaList "EquipamentosCodigo"
                     Case "Ocorrencias Por Status"
                            FRecarregaList "StatusPatrimonio"
                     Case "Ordem de Serviço Terceiros por Cliente"
                            FRecarregaList "Clientes"
                     Case "Ordem de Serviço Terceiros Por Status"
                            FRecarregaList "StatusOrdemServico"
                     Case "Estoque de Peças"
                            FRecarregaList "Pecas"
                     Case "Movimentação de Peças"
                            FRecarregaList "Pecas"
                     Case "Pedidos de Compra"
                     Case "Ordem de Serviço Interna por Patrimonio"
                          FRecarregaList "Patrimonios"
                     Case "Ordem de Serviço Interna Por Status"
                          FRecarregaList "StatusOrdemServico"
                     Case "Gastos Por Equipamento"
                          FRecarregaList "Patrimonios"
                    Case Else
                           Let FlagON = False
                           mcroundbuttonTitulo.Caption = vbNullString
          End Select

          
          If FlagON Then
             ListEscolher(0).Visible = True
             ListSelecionado(0).Visible = True
             LabelEscolher(0).Visible = True
             LabelSelecionado(0).Visible = True
          End If
          
          mcroundbuttonReport(0).Enabled = True
          nodx.EnsureVisible
          S_EndOFMessage
End Sub

Private Sub txtBusca_Change(Index As Integer)
        If Trim(txtBusca(Index).Text) = vbNullString Then ListEscolher(Index).ListIndex = 0: Exit Sub
        SBuscaListBox Index
End Sub

Private Sub txtBusca_DragOver(Index As Integer, Source As Control, X As Single, Y As Single, State As Integer)
          Select Case State
                   Case 0: Source.MousePointer = 12
                   Case 1: Source.MousePointer = 0
          End Select
End Sub

Private Sub txtBusca_GotFocus(Index As Integer)
           With txtBusca(Index)
                  .SelLength = .MaxLength
                  .BackColor = IniColorGoFocus
           End With
End Sub

Private Sub txtBusca_KeyPress(Index As Integer, KeyAscii As Integer)
          On Error GoTo errTxtBusca
          
          If KeyAscii = vbKeyReturn Then
             With ListEscolher(Index)
                  If .ListIndex > 0 Then
                     ListSelecionado(Index).AddItem .List(.ListIndex)
                     ListSelecionado(Index).ItemData(ListSelecionado(Index).NewIndex) = .ItemData(.ListIndex)
                     If Not .ListIndex Then .RemoveItem .ListIndex
                  End If
                  txtBusca(Index).Text = vbNullString
             End With
          End If
          
errTxtBusca:
End Sub

Private Sub txtBusca_LostFocus(Index As Integer)
          txtBusca(Index).BackColor = IniColorLostFocus
End Sub
Private Sub FRecarregaList(Arquivo As String)
        
        Dim CountForArray As Integer
        Dim CountFor As Integer
        Dim CountSSTab As Integer
        Dim TablesDB As New ADOX.Table
        Dim ColumnFields As New ADOX.Column
        For CountForArray = 0 To UBound(pToReportOption)
            If Trim(pToReportOption(CountForArray, 0)) <> vbNullString Then
                rstReport.Open "Pesquisa_" & Arquivo, CnnConexao, adOpenKeyset, adLockReadOnly
                SLoadListCustomers CountForArray
                rstReport.Close
            End If
        Next
End Sub

Private Sub TxtQuantidade_GotFocus()
        With TxtQuantidade
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If TxtQuantidade.Text = vbNullString Then TxtQuantidade.Text = 1
           actDateBegin.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub TxtQuantidade_LostFocus()
        TxtQuantidade.BackColor = IniColorLostFocus
End Sub

Private Sub SCalculaComissoes()
             Dim rstComissoesDataPagamento As New ADODB.Recordset
             Dim sqlComissoesDataPagamento As String
             Dim Comissao As Double
             
             Let sqlComissoesDataPagamento = "Select FlagComissoesPorDataPagamento From Vendas_ConfiguracaoFaturamento " & _
                                             "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
        
             Set rstComissoesDataPagamento = CreateObject("ADODB.RecordSet")
             Set rstComissoesDataPagamento.ActiveConnection = CnnConexao
             rstComissoesDataPagamento.Open sqlComissoesDataPagamento, , adOpenKeyset, adCmdTable
             With rstComissoesDataPagamento
                   If .RecordCount > 0 Then
                      .MoveLast: .MoveFirst
                      CalcularComissaoDataPagamento = !FlagComissoesPorDataPagamento
                   End If
             End With
             
             CnnConexao.Execute "Delete * From Temp_Comissoes"
             
             If Left(EmpresaNome, 2) = "WG" Then
                     Set cmdComissoes.ActiveConnection = CnnConexao
                         cmdComissoes.CommandText = IIf(CalcularComissaoDataPagamento, "SP_ReturnComissoesLocacoes", "SP_ReturnComissoesLocacoesDataFatura")
                     Set rstComissoes = cmdComissoes.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                     
                     With rstComissoes
                         If .RecordCount > 0 Then .MoveFirst
                         Do While Not .EOF
                                If !NumeroFatura <> vbNullString And !ID_Vendedor > 0 Then
                                        If CalcularComissaoDataPagamento Then
                                                CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataPagamento, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                   "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & !DataPagamento & "', '" & Format(!DataInicioContrato, "dd/mm/yyyy") & "', '" & !DiasContrato & "', 'LOCAÇÃO', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                        Else
                                                CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                   "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & Format(!DataFatura, "dd/mm/yyyy") & "', '" & !DiasContrato & "', '" & !SubGrupo & "', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                        End If
                                End If
                                .MoveNext
                         Loop
                     End With
                     Set cmdComissoes = Nothing
                     rstComissoes.Close
                     
                     Set cmdComissoes.ActiveConnection = CnnConexao
                         cmdComissoes.CommandText = IIf(CalcularComissaoDataPagamento, "SP_ReturnComissoesRenovacao", "SP_ReturnComissoesRenovacaoDataFatura")
                     Set rstComissoes = cmdComissoes.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                     
                     With rstComissoes
                         If .RecordCount > 0 Then .MoveFirst
                         Do While Not .EOF
                                If !NumeroFatura <> vbNullString And !ID_Vendedor > 0 Then
                                        If CalcularComissaoDataPagamento Then
                                                CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataPagamento, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                   "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & !DataPagamento & "', '" & Format(!DataInicioContrato, "dd/mm/yyyy") & "', '" & !DiasContrato & "', 'RENOVAÇÃO', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                        Else
                                                CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                   "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & Format(!DataFatura, "dd/mm/yyyy") & "', '" & !DiasContrato & "', ' " & !SubGrupo & "', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"

                                        End If
                                End If
                                .MoveNext
                         Loop
                     End With
                     Set cmdComissoes = Nothing
                     rstComissoes.Close
                     
                     Set cmdComissoes.ActiveConnection = CnnConexao
                         cmdComissoes.CommandText = "SP_ReturnComissoesVendasDataFatura"
                     Set rstComissoes = cmdComissoes.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                     
                     With rstComissoes
                         If .RecordCount > 0 Then .MoveFirst
                         Do While Not .EOF
                                If !NumeroFatura <> vbNullString And !ID_Vendedor > 0 Then
                                        If CalcularComissaoDataPagamento Then
                                                CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataPagamento, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                   "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & !DataPagamento & "', '" & Format(!DataInicioContrato, "dd/mm/yyyy") & "', '" & !DiasContrato & "', 'RENOVAÇÃO', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                        Else
                                                CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                   "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & Format(!DataFatura, "dd/mm/yyyy") & "', '" & !DiasContrato & "', ' " & !SubGrupo & "', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"

                                        End If
                                End If
                                .MoveNext
                         Loop
                     End With
                     Set cmdComissoes = Nothing
                     rstComissoes.Close
             Else
                     Set cmdComissoes.ActiveConnection = CnnConexao
                     If ComForma.Text = "Faturas Recebidas" Then
                            cmdComissoes.CommandText = IIf(CalcularComissaoDataPagamento, "SP_ReturnComissoesLocacoes", "SP_ReturnComissoesLocacoesDataFatura")
                     Else
                            cmdComissoes.CommandText = IIf(CalcularComissaoDataPagamento, "SP_ReturnComissoesLocacoesAPagar", "SP_ReturnComissoesLocacoesDataFatura")
                     End If
                     Set rstComissoes = cmdComissoes.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                     
                     With rstComissoes
                         If .RecordCount > 0 Then .MoveFirst
                         Do While Not .EOF
                                If !NumeroFatura <> vbNullString And !ID_Vendedor > 0 Then
                                        If CalcularComissaoDataPagamento Then
                                                If IsNull(!DataPagamento) Then
                                                        CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                           "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "',  '" & Format(!DataInicioContrato, "dd/mm/yyyy") & "', '" & !DiasContrato & "', 'LOCAÇÃO', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                                Else
                                                        CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataPagamento, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                           "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & !DataPagamento & "', '" & Format(!DataInicioContrato, "dd/mm/yyyy") & "', '" & !DiasContrato & "', 'LOCAÇÃO', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                                End If
                                        Else
                                                CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                   "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & Format(!DataFatura, "dd/mm/yyyy") & "', '" & !DiasContrato & "', 'LOCAÇÃO', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                        End If
                                End If
                                .MoveNext
                         Loop
                     End With
                     Set cmdComissoes = Nothing
                     rstComissoes.Close
                     
                     Set cmdComissoes.ActiveConnection = CnnConexao
                     If ComForma.Text = "Faturas Recebidas" Then
                         cmdComissoes.CommandText = IIf(CalcularComissaoDataPagamento, "SP_ReturnComissoesRenovacao", "SP_ReturnComissoesRenovacaoDataFatura")
                     Else
                          cmdComissoes.CommandText = IIf(CalcularComissaoDataPagamento, "SP_ReturnComissoesRenovacaoAPagar", "SP_ReturnComissoesRenovacaoDataFatura")
                     End If
                     Set rstComissoes = cmdComissoes.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                     
                     With rstComissoes
                         If .RecordCount > 0 Then .MoveFirst
                         Do While Not .EOF
                                If !NumeroFatura <> vbNullString And !ID_Vendedor > 0 Then
                                        If CalcularComissaoDataPagamento Then
                                                If IsNull(!DataPagamento) Then
                                                    CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                       "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & Format(!DataInicioContrato, "dd/mm/yyyy") & "', '" & !DiasContrato & "', 'RENOVAÇÃO', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                                Else
                                                    CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataPagamento, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                       "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & !DataPagamento & "', '" & Format(!DataInicioContrato, "dd/mm/yyyy") & "', '" & !DiasContrato & "', 'RENOVAÇÃO', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                                
                                                End If
                                        Else
                                                CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                   "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & F_ChangerAccent(!Nome) & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & Format(!DataFatura, "dd/mm/yyyy") & "', '" & !DiasContrato & "', 'RENOVAÇÃO', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"

                                        End If
                                End If
                                .MoveNext
                         Loop
                     End With
                     Set cmdComissoes = Nothing
                     rstComissoes.Close
             End If
             
             Set cmdComissoes.ActiveConnection = CnnConexao
             If ComForma.Text = "Faturas Recebidas" Then
                 cmdComissoes.CommandText = IIf(CalcularComissaoDataPagamento, "SP_ReturnComissoesManutencao", "SP_ReturnComissoesManutencaoDataFatura")
             Else
                  cmdComissoes.CommandText = IIf(CalcularComissaoDataPagamento, "SP_ReturnComissoesManutencaoAPagar", "SP_ReturnComissoesManutencaoDataFatura")
             End If
             Set rstComissoes = cmdComissoes.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
             
             With rstComissoes
                 If .RecordCount > 0 Then .MoveFirst
                 Do While Not .EOF
                        If !NumeroFatura <> vbNullString And !ID_Vendedor > 0 Then
                                If CalcularComissaoDataPagamento Then
                                        If IsNull(!DataPagamento) Then
                                                CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                   "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & Format(!DataFatura, "dd/mm/yyyy") & "', '0', 'MANUTENÇÃO', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                        
                                        Else
                                                CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataPagamento, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                                   "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & !DataPagamento & "', '" & Format(!DataFatura, "dd/mm/yyyy") & "', '0', 'MANUTENÇÃO', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                        End If
                                Else
                                        CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                           "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & Format(!DataFatura, "dd/mm/yyyy") & "', '0', 'MANUTENÇÃO', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                End If
                        End If
                        .MoveNext
                 Loop
             End With
             Set cmdComissoes = Nothing
             rstComissoes.Close
             
             Set cmdComissoes.ActiveConnection = CnnConexao
             If ComForma.Text = "Faturas Recebidas" Then
                cmdComissoes.CommandText = IIf(CalcularComissaoDataPagamento, "SP_ReturnComissoesFuros", "SP_ReturnComissoesFurosDataFatura")
                'cmdComissoes.CommandText = "SP_ReturnComissoesFurosDataFatura"
             Else
                 cmdComissoes.CommandText = IIf(CalcularComissaoDataPagamento, "SP_ReturnComissoesFurosAPagar ", "SP_ReturnComissoesFurosDataFatura")
             End If
             Set rstComissoes = cmdComissoes.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
             
             With rstComissoes
                 If .RecordCount > 0 Then .MoveFirst
                 Do While Not .EOF
                          If !Comissao <> vbNullString And !ID_Vendedor > 0 Then
                                If CalcularComissaoDataPagamento Then
                                         If IsNull(!DataPagamento) Then
                                                CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                           "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Cliente & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & Format(!DataFatura, "dd/mm/yyyy") & "', '0', 'FUROS', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                        
                                         Else
                                                CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataPagamento, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                           "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Cliente & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & !DataPagamento & "', '" & Format(!DataFatura, "dd/mm/yyyy") & "', '0', 'FUROS', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                         End If
                                Else
                                        CnnConexao.Execute "Insert into Temp_Comissoes (ID_Empresa, ID_Vendedor, Cliente, Contrato, Fatura, DataInicioContrato, DiasContrato, Situacao, Total, Comissao) " & _
                                                           "Values (" & EmpresaID & ", " & !ID_Vendedor & ", '" & !Nome & "', '" & !Contrato & "', '" & !NumeroFatura & "', '" & Format(!DataFatura, "dd/mm/yyyy") & "', '0', 'FUROS', " & Replace(Replace(!TotalOrcamento, ".", ""), ",", ".") & ", " & Replace(Replace(!Comissao, ".", ""), ",", ".") & ")"
                                End If
                          End If
                          .MoveNext
                 Loop
             End With
             Set cmdComissoes = Nothing
             rstComissoes.Close

End Sub

Private Sub SDadosImpressao(ReceitasAbertas As Boolean)
             CnnConexao.Execute "Delete * from Temp_Relatorio"
             
             Set cmdRecebidas.ActiveConnection = CnnConexao
                 cmdRecebidas.CommandText = "SP_ReturnContasRecebidasPorCliente"
             Set rstRecebidas = cmdRecebidas.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
             
             With rstRecebidas
                 If .RecordCount > 0 Then .MoveFirst
                 Do While Not .EOF
                        CnnConexao.Execute "Insert into Temp_Relatorio (Lancamento, DataRegistro, Vencimento, DataPagamento, ID_Cliente, Estabelecimento, Documento, Objeto,  Valor) " & _
                                           "Values (" & !ID_Financas & ", '" & Format(!DataCadastro, "dd/mm/yyyy") & "', '" & Format(!DataVencimento, "dd/mm/yyyy") & "', '" & Format(!DataPagamento, "dd/mm/yyyy") & "', " & !ID_Cliente & ", '" & Replace(!Nome, "'", "") & "', '" & !Documento & "', '" & !Objeto & "', " & Replace(!ValorPago, ",", ".") & ")"
                        .MoveNext
                 Loop
                 .Close
             End With
             Set rstRecebidas = Nothing
             
            Set cmdRecebidasParcial.ActiveConnection = CnnConexao
                cmdRecebidasParcial.CommandText = "SP_ReturnContasRecebidasPorClienteParcial"
            Set rstRecebidasParcial = cmdRecebidasParcial.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
            
            With rstRecebidasParcial
                 If .RecordCount > 0 Then .MoveFirst
                 Do While Not .EOF
                         CnnConexao.Execute "Insert into Temp_Relatorio (Lancamento, DataRegistro, Vencimento, DataPagamento, ID_Cliente, Estabelecimento, Documento, Objeto,  Valor) " & _
                                           "Values (" & !ID_Financas & ", '" & Format(!DataCadastro, "dd/mm/yyyy") & "', '" & Format(!DataVencimento, "dd/mm/yyyy") & "', '" & Format(!DataPagamento, "dd/mm/yyyy") & "', " & !ID_Cliente & ", '" & Replace(!Nome, "'", "") & "', '" & !Documento & "', '" & !Objeto & " PARCIAL " & "', " & Replace(!ValorPago, ",", ".") & ")"
                        .MoveNext
                 Loop
                 .Close
            End With
            Set rstRecebidasParcial = Nothing
            If ReceitasAbertas Then
                    Set cmdReceitasAbertas.ActiveConnection = CnnConexao
                        cmdReceitasAbertas.CommandText = "SPReturn_ReceitasEmAberto"
                    Set rstReceitasAbertas = cmdReceitasAbertas.Execute(, Array(EmpresaID, actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                    If ReceitasAbertas Then
                        With rstReceitasAbertas
                             If .RecordCount > 0 Then .MoveFirst
                             Do While Not .EOF
                                     CnnConexao.Execute "Insert into Temp_Relatorio (Lancamento, DataRegistro, Vencimento, ID_Cliente, Estabelecimento, Documento, Objeto,  Valor) " & _
                                                       "Values (" & !ID_Financas & ", '" & Format(!DataCadastro, "dd/mm/yyyy") & "', '" & Format(!DataVencimento, "dd/mm/yyyy") & "', " & !ID_Cliente & ", '" & Replace(!Nome, "'", "") & "', '" & !Documento & "', '" & !Objeto & "', " & Replace(!ValorLiquido, ",", ".") & ")"
                                    .MoveNext
                             Loop
                        End With
                        rstReceitasAbertas.Close
                    End If
           End If

End Sub



