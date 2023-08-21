VERSION 5.00
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form EventosReport 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatorios "
   ClientHeight    =   6045
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11490
   Icon            =   "Estoque_Report.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6045
   ScaleWidth      =   11490
   Begin VB.Frame FrameQuantidade 
      Caption         =   "Quantidade de Etiquetas"
      ForeColor       =   &H00800000&
      Height          =   735
      Left            =   4440
      TabIndex        =   32
      Top             =   5280
      Visible         =   0   'False
      Width           =   3135
      Begin VB.TextBox TxtQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   405
         Left            =   240
         MaxLength       =   5
         TabIndex        =   33
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Frame FrameVctoOuEmissao 
      Caption         =   "Emitir Relatorio por :"
      Height          =   735
      Left            =   4440
      TabIndex        =   30
      Top             =   5280
      Visible         =   0   'False
      Width           =   3135
      Begin VB.ComboBox ComEmitirPor 
         Height          =   315
         Left            =   120
         TabIndex        =   31
         Top             =   240
         Width           =   2775
      End
   End
   Begin VB.Frame FrameSaldoInicial 
      Caption         =   "Saldo Inicial do Fluxo de Caixa"
      Height          =   735
      Left            =   4440
      TabIndex        =   28
      Top             =   4320
      Width           =   3135
      Begin VB.TextBox TxtSaldoInicial 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   120
         MaxLength       =   12
         TabIndex        =   29
         ToolTipText     =   "Saldo Inicial do Fluxo de Caixa"
         Top             =   240
         Width           =   2415
      End
   End
   Begin VB.PictureBox PictureReport 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   735
      Left            =   4560
      ScaleHeight     =   735
      ScaleWidth      =   6900
      TabIndex        =   22
      Top             =   0
      Width           =   6900
      Begin VB.Label LabelTitulo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   495
         Left            =   120
         TabIndex        =   23
         Top             =   120
         Width           =   6495
      End
   End
   Begin VB.Frame FrameModeList 
      Caption         =   "Qual forma de relatórios deseja ?"
      Height          =   735
      Left            =   4440
      TabIndex        =   19
      Top             =   5280
      Visible         =   0   'False
      Width           =   3135
      Begin VB.ComboBox ComForma 
         Height          =   315
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Width           =   2775
      End
   End
   Begin VB.Frame FrameDate 
      Caption         =   "Periodo"
      Height          =   1215
      Left            =   7800
      TabIndex        =   14
      Top             =   4800
      Width           =   3615
      Begin rdActiveDate.ActiveDate actDateBegin 
         Height          =   315
         Left            =   2040
         TabIndex        =   15
         Top             =   240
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
         Left            =   2040
         TabIndex        =   16
         Top             =   720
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
         Left            =   240
         TabIndex        =   18
         Top             =   720
         Width           =   1800
      End
      Begin VB.Label LabelImpression 
         AutoSize        =   -1  'True
         Caption         =   "Informe a data Inicial:"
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
         Index           =   3
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Width           =   1875
      End
   End
   Begin VB.Frame FrameOrderBy 
      Caption         =   "Qual campo deseja a Ordem ?"
      Height          =   735
      Left            =   4440
      TabIndex        =   12
      Top             =   4320
      Width           =   3135
      Begin VB.ComboBox ComOrdem 
         Height          =   315
         Left            =   120
         TabIndex        =   13
         Top             =   240
         Width           =   2775
      End
   End
   Begin MSComctlLib.ProgressBar ProgressBarReport 
      Height          =   270
      Left            =   4560
      TabIndex        =   0
      Top             =   4125
      Visible         =   0   'False
      Width           =   3495
      _ExtentX        =   6165
      _ExtentY        =   476
      _Version        =   393216
      Appearance      =   1
   End
   Begin TabDlg.SSTab SSTabReport 
      Height          =   3300
      Left            =   4560
      TabIndex        =   1
      Top             =   795
      Width           =   6855
      _ExtentX        =   12091
      _ExtentY        =   5821
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Tab 0"
      TabPicture(0)   =   "Estoque_Report.frx":1CFA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "LabelEscolher(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "LabelSelecionado(0)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "txtBusca(0)"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "ListEscolher(0)"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "ListSelecionado(0)"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).ControlCount=   5
      TabCaption(1)   =   "Tab 1"
      TabPicture(1)   =   "Estoque_Report.frx":1D16
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "ListSelecionado(1)"
      Tab(1).Control(1)=   "ListEscolher(1)"
      Tab(1).Control(2)=   "txtBusca(1)"
      Tab(1).Control(3)=   "LabelSelecionado(1)"
      Tab(1).Control(4)=   "LabelEscolher(1)"
      Tab(1).ControlCount=   5
      Begin VB.ListBox ListSelecionado 
         BackColor       =   &H00C0FFFF&
         Height          =   2595
         Index           =   0
         Left            =   3465
         OLEDropMode     =   1  'Manual
         Sorted          =   -1  'True
         TabIndex        =   7
         Top             =   660
         Width           =   3300
      End
      Begin VB.ListBox ListEscolher 
         BackColor       =   &H00C0FFFF&
         Height          =   2205
         Index           =   0
         Left            =   60
         OLEDropMode     =   1  'Manual
         Sorted          =   -1  'True
         TabIndex        =   6
         Top             =   660
         Width           =   3360
      End
      Begin VB.ListBox ListSelecionado 
         BackColor       =   &H00C0FFFF&
         Height          =   2595
         Index           =   1
         Left            =   -71540
         OLEDropMode     =   1  'Manual
         TabIndex        =   5
         Top             =   660
         Width           =   3300
      End
      Begin VB.ListBox ListEscolher 
         BackColor       =   &H00C0FFFF&
         Height          =   2205
         Index           =   1
         Left            =   -74940
         OLEDropMode     =   1  'Manual
         TabIndex        =   4
         Top             =   660
         Width           =   3360
      End
      Begin VB.TextBox txtBusca 
         Height          =   315
         Index           =   0
         Left            =   60
         TabIndex        =   3
         Top             =   2895
         Width           =   3375
      End
      Begin VB.TextBox txtBusca 
         Height          =   315
         Index           =   1
         Left            =   -74940
         TabIndex        =   2
         Top             =   2895
         Width           =   3375
      End
      Begin VB.Label LabelSelecionado 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Selecionados:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   0
         Left            =   3480
         TabIndex        =   11
         Top             =   420
         Width           =   1515
      End
      Begin VB.Label LabelEscolher 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Á Escolher:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   0
         Left            =   120
         TabIndex        =   10
         Top             =   420
         Width           =   1200
      End
      Begin VB.Label LabelSelecionado 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Selecionados:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   1
         Left            =   -71520
         TabIndex        =   9
         Top             =   420
         Width           =   1515
      End
      Begin VB.Label LabelEscolher 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Á Escolher:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   1
         Left            =   -74880
         TabIndex        =   8
         Top             =   420
         Width           =   1200
      End
   End
   Begin MSComctlLib.ImageList imageReport 
      Left            =   600
      Top             =   840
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
            Picture         =   "Estoque_Report.frx":1D32
            Key             =   "iRelatorio"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Estoque_Report.frx":204E
            Key             =   "iListagem"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imaMenuLocal 
      Left            =   0
      Top             =   840
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Estoque_Report.frx":236A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Estoque_Report.frx":27BE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Estoque_Report.frx":83E2
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.TreeView TreeViewReport 
      Height          =   5055
      Left            =   0
      TabIndex        =   21
      Top             =   720
      Width           =   4455
      _ExtentX        =   7858
      _ExtentY        =   8916
      _Version        =   393217
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   6
      FullRowSelect   =   -1  'True
      HotTracking     =   -1  'True
      SingleSel       =   -1  'True
      BorderStyle     =   1
      Appearance      =   1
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
      Height          =   615
      Index           =   0
      Left            =   0
      TabIndex        =   24
      ToolTipText     =   "Relatórios"
      Top             =   0
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   1085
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
      Picture         =   "Estoque_Report.frx":E004
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonReport 
      Height          =   615
      Index           =   1
      Left            =   1080
      TabIndex        =   25
      ToolTipText     =   "Sair do Lançamento."
      Top             =   0
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   1085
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
      Picture         =   "Estoque_Report.frx":FD0E
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonReport 
      Height          =   615
      Index           =   3
      Left            =   9840
      TabIndex        =   26
      ToolTipText     =   "Avançar"
      Top             =   4155
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   1085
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
      Picture         =   "Estoque_Report.frx":FE6D
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonReport 
      Height          =   615
      Index           =   2
      Left            =   8280
      TabIndex        =   27
      ToolTipText     =   "Voltar"
      Top             =   4155
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   1085
      Caption         =   "Voltar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Estoque_Report.frx":10187
      BackColor       =   14215660
   End
End
Attribute VB_Name = "EventosReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstReport As New ADODB.Recordset
Dim CatalogTables As New ADOX.Catalog
Dim rstTempRelatorio As New ADODB.Recordset
Dim rstTemp As New ADODB.Recordset
Dim cmdTempRelatorio As New ADODB.Command

Dim SqlViewMember As String
Dim SqlViewAssociates As String

Dim Nos As Node
Dim nodx As Node

Dim ReportStart As String
Dim ButtonLeftAndRight As Integer
Dim CrystalStructure As String
Dim ArraySSTab() As Integer

Dim arrayTabela() As String
Dim CountForListBox As Integer
Dim FlagNavegarEntreLists As Boolean
Dim FlagNavegarEntreBusca As Boolean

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
    Dim S As String
    
    MinIndex = 0
    MaxIndex = ListEscolher(argIndex).ListCount - 1
    S = Trim(txtBusca(argIndex).Text)
    While 1
        MidIndex = (MinIndex + MaxIndex) / 2
        If MaxIndex < MinIndex Then
            ListEscolher(argIndex).ListIndex = -1
            Exit Sub
        End If
        If StrComp(S, Left$(ListEscolher(argIndex).List(MidIndex), Len(S)), 1) > 0 Then
            MinIndex = MidIndex + 1
        ElseIf StrComp(S, Left$(ListEscolher(argIndex).List(MidIndex), Len(S)), 1) < 0 Then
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
          
          If IniToEnvironmentTratamentoDeErros Then
             On Error GoTo 0
          Else
             On Error GoTo errGoSToNew
          End If
          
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
          
          S_EndOFMessage
          Exit Sub
          
errGoSToNew:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToNew", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SStart(aSearch As String)
     
        'On Error GoTo GoSSTart
        
        Dim cmdRecebidas As New ADODB.Command
        Dim cmdReceitasAbertas As New ADODB.Command
        Dim cmdRecebidasParcial As New ADODB.Command
        
        Dim rstRecebidas As New ADODB.Recordset
        Dim rstRecebidasParcial As New ADODB.Recordset
        Dim rstReceitasAbertas As New ADODB.Recordset
        
        Dim TableInToReport As String
        Dim Formula As String
        Dim axSaldoInicial As Double
        Dim AxObservacao As String

        'Contradores
        Dim CountSelecionado As Integer
        Dim CountTotal As Integer
        Dim CountForSSTab As Integer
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
        Dim SqlTempRelatorio As String
        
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
                        ReDim KeyEstrangeira(0 To 1)
        FrameSaldoInicial.Visible = False
        Let Formula = vbNullString
         
        S_Message "Montando formula e estrutura do relatório"
                        Select Case UCase(aSearch)
                                 Case "EMPRESAS"
                                         Let Formula = "not {Cadastro_Empresas.FlagExclusao}"
                                         Let TableInToReport = "Cadastro_Empresas"
                                         Let KeyEstrangeira(0) = "ID_Empresa"
                                         Let CrystalStructure = "Lis_Empresas" & FormaDoReport & ".rpt"
                                 Case "CLIENTES"
                                         Let Formula = "not {Cadastro_Clientes.FlagExclusao}  "
                                         Let TableInToReport = "Cadastro_Clientes"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let CrystalStructure = "Lis_Clientes" & FormaDoReport & ".rpt"
                                 Case "BANCOS"
                                         Let Formula = "not {Cadastro_Bancos.FlagExclusao}"
                                         Let TableInToReport = "Cadastro_Bancos"
                                         Let KeyEstrangeira(0) = "ID_Bancos"
                                         Let CrystalStructure = "Lis_Bancos.rpt"
                                 Case "FORNECEDOR"
                                         Let Formula = "not {Cadastro_Fornecedor.FlagExclusao}"
                                         Let TableInToReport = "Cadastro_Fornecedor"
                                         Let KeyEstrangeira(0) = "ID_Fornecedor"
                                         Let CrystalStructure = "Lis_Fornecedor" & FormaDoReport & ".rpt"
                                 Case "GRUPOS"
                                         Let Formula = "not {Cadastro_Grupos.FlagExclusao}"
                                         Let TableInToReport = "Cadastro_Grupos"
                                         Let KeyEstrangeira(0) = "ID_Grupo"
                                         Let CrystalStructure = "Lis_Grupos" & FormaDoReport & ".rpt"
                                 Case "GRUPOS E SUBGRUPOS"
                                         Let Formula = "not {Cadastro_Grupos.FlagExclusao}"
                                         Let TableInToReport = "Cadastro_Grupos"
                                         Let KeyEstrangeira(0) = "ID_Grupo"
                                         Let CrystalStructure = "Lis_GruposSubGrupos.rpt"
                                 Case "AGENCIA"
                                         Let Formula = "not {Cadastro_Agencias.FlagExclusao}"
                                         Let TableInToReport = "Cadastro_Agencias"
                                         Let KeyEstrangeira(0) = "ID_Agencia"
                                         Let CrystalStructure = "Lis_Agencia" & FormaDoReport & ".rpt"
                                 Case "AGENCIA E CONTA"
                                         Let Formula = "not {Cadastro_Agencias.FlagExclusao}"
                                         Let TableInToReport = "Cadastro_Agencias"
                                         Let KeyEstrangeira(0) = "ID_Agencia"
                                         Let CrystalStructure = "Lis_AgenciaEConta" & FormaDoReport & ".rpt"
                                 Case "A RECEBER"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0 "
                                        If ComEmitirPor.Text = "Vencimento" Then
                                                Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Else
                                                Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         End If
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasAReceberPor" & ComEmitirPor.Text & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "A RECEBER POR BANCO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         'Let KeyEstrangeira(0) = "ID_Financas"
                                         Let KeyEstrangeira(0) = "ID_Banco"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasAReceberPorBanco.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "A RECEBER POR CLIENTE"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasAReceberPorCliente.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 
                                 Case "A RECEBER POR GRUPO E SUBGRUPO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_SubGrupo"
                                         Let KeyEstrangeira(1) = "ID_SubGrupo"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasAReceberPorGrupoESubGrupo" & FormaDoReport & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "RECEBIDAS"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}>0"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Financas"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasRecebidas.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                Case "RECEBIDAS POR BANCO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}<>0"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         'Let KeyEstrangeira(0) = "ID_Financas"
                                         Let KeyEstrangeira(0) = "ID_Banco"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasRecebidasPorBanco.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                       
                                 Case "RECEBIDAS POR CLIENTE"
                                         CnnConexao.Execute "Delete * from Temp_Relatorio"
                                         
                                         Set cmdRecebidas.ActiveConnection = CnnConexao
                                             cmdRecebidas.CommandText = "SP_ReturnContasRecebidasPorCliente"
                                         Set rstRecebidas = cmdRecebidas.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                         
                                         With rstRecebidas
                                             If .RecordCount > 0 Then .MoveFirst
                                             Do While Not .EOF
                                                    CnnConexao.Execute "Insert into Temp_Relatorio (Lancamento, DataRegistro, Vencimento, DataPagamento, ID_Cliente, Estabelecimento, Documento, Objeto,  Valor) " & _
                                                                       "Values (" & !ID_Financas & ", '" & Format(!DataCadastro, "dd/mm/yyyy") & "', '" & Format(!DataVencimento, "dd/mm/yyyy") & "', '" & Format(!DataPagamento, "dd/mm/yyyy") & "', " & !ID_Cliente & ", '" & !Nome & "', '" & !Documento & "', '" & !Objeto & "', " & Replace(!ValorPago, ",", ".") & ")"
                                                    .MoveNext
                                             Loop
                                         End With
                                         rstRecebidas.Close
                                         
                                        Set cmdRecebidasParcial.ActiveConnection = CnnConexao
                                            cmdRecebidasParcial.CommandText = "SP_ReturnContasRecebidasPorClienteParcial"
                                        Set rstRecebidasParcial = cmdRecebidasParcial.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                        
                                        With rstRecebidasParcial
                                             If .RecordCount > 0 Then .MoveFirst
                                             Do While Not .EOF
                                                     CnnConexao.Execute "Insert into Temp_Relatorio (Lancamento, DataRegistro, Vencimento, DataPagamento, ID_Cliente, Estabelecimento, Documento, Objeto,  Valor) " & _
                                                                       "Values (" & !ID_Financas & ", '" & Format(!DataCadastro, "dd/mm/yyyy") & "', '" & Format(!DataVencimento, "dd/mm/yyyy") & "', '" & Format(!DataPagamento, "dd/mm/yyyy") & "', " & !ID_Cliente & ", '" & !Nome & "', '" & !Documento & "', '" & !Objeto & " PARCIAL " & "', " & Replace(!ValorPago, ",", ".") & ")"
                                                    .MoveNext
                                             Loop
                                        End With
                                        rstRecebidasParcial.Close
                                        
                                         Let SqlTempRelatorio = "Select * From Temp_Relatorio " & _
                                                                "Where ((Temp_Relatorio.FlagExclusao)=False) "

                                         Set rstTempRelatorio = CreateObject("ADODB.RecordSet")
                                         Set rstTempRelatorio.ActiveConnection = CnnConexao
                                         rstTempRelatorio.Open SqlTempRelatorio, , adOpenKeyset, adCmdTable
                                        
                                         Let Formula = "not {Temp_Relatorio.FlagExclusao} "
                                        'Let Formula = "not {Financeiro_Financas.FlagExclusao} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}<>0"
                                        'Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                        '                       CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                        'Let TableInToReport = "Financeiro_Financas"
                                         Let TableInToReport = "Temp_Relatorio"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasRecebidasPorCliente.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                          
                                         
                                         
                                 Case "RECEBIDAS POR GRUPO E SUBGRUPO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}<>0"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Financas"
                                         Let KeyEstrangeira(1) = "ID_SubGrupo"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasRecebidasPorGrupoESubGrupo" & FormaDoReport & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "RECEBIDAS E NÃO RECEBIDAS"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao}"
                                         Let Formula = Formula & "and {Financeiro_Financas.Vencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Financas"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasRecebidasENaoRecebidas" & FormaDoReport & ".rpt"
                                 Case "POSIÇÃO DE CLIENTES"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}<>0"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_PosicaoDeClientes.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "PAGAMENTOS E RECEBIMENTOS"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao}"
                                         Let Formula = Formula & "and {Financeiro_Financas.Vencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Financas"
                                         Let KeyEstrangeira(1) = "ID_Banco"
                                         Let KeyEstrangeira(2) = "ID_SubGrupo"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_PagamentosERecebimentos.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "PAGAMENTOS E RECEBIMENTOS POR SUBGRUPO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_SubGrupo"
                                        'Let KeyEstrangeira(1) = "ID_Banco"
                                        'Let KeyEstrangeira(2) = "ID_SubGrupo"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_PagamentosERecebimentosPorGrupo" & FormaDoReport & ".rpt"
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
                                         Let KeyEstrangeira(0) = "ID_Financas"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasAPagarPor" & ComEmitirPor.Text & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "PAGAS"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}>0"
                                           Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Financas"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasPagas.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
               
                                Case "PAGAS POR GRUPO E SUBGRUPO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}>0"
                                         If ComEmitirPor.Text = "Vencimento" Then
                                            Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Else
                                            Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                  CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         End If
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_SubGrupo"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasPagasPorGrupoESubGrupo" & FormaDoReport & "Por" & ComEmitirPor.Text & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                Case "PAGAS POR FORNECEDOR"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago} > 0 "
                                         Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"  '   "ID_Financas"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasPagasPorFornecedor.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "PAGAS E A PAGAR"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} "
                                         Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasPagasEaPagar.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "PAGAS E A PAGAR POR GRUPO E SUBGRUPO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} "
                                         If ComEmitirPor.Text = "Vencimento" Then
                                                Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                       CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Else
                                                Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                       CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         End If
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_SubGrupo"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasPagasEaPagarPorGrupoeSubGrupo" & FormaDoReport & "Por" & ComEmitirPor.Text & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                 Case "A PAGAR POR BANCO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao}  and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Financas"
                                         Let KeyEstrangeira(1) = "ID_Banco"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasAPagarPorBanco" & FormaDoReport & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "A PAGAR POR FORNECEDOR"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0"
                                         If ComEmitirPor.Text = "Vencimento" Then
                                                Let Formula = Formula & " and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Else
                                                Let Formula = Formula & " and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         End If
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasAPagarPorFornecedorPor" & ComEmitirPor.Text & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                 Case "A PAGAR POR GRUPO E SUBGRUPO"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado}  and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0 "
                                         If ComEmitirPor.Text = "Vencimento" Then
                                                Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Else
                                                Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                                      CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         End If
                                         Let TableInToReport = "Financeiro_Financas"
                                         'Let KeyEstrangeira(0) = "ID_Financas"
                                         Let KeyEstrangeira(0) = "ID_SubGrupo"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_ContasAPagarPorGrupoESubGrupo" & FormaDoReport & "Por" & ComEmitirPor.Text & ".rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "POSIÇÃO DE FORNECEDORES"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagCancelado} and not {Financeiro_Financas.FlagOperacao}"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "Rel_PosicaoDeFornecedores.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "FLUXO DE CAIXA"
                                         If TxtSaldoInicial.Text = "" Then TxtSaldoInicial.Text = "0,00"
                                         Dim SqlFluxoDespesas As String
                                         
                                         CnnConexao.Execute "Delete * from Temp_Relatorio"
                                         
                                         Dim rstFluxoReceitas  As New ADODB.Recordset
                                         Dim cmdFluxoReceitas  As New ADODB.Command
                                         Dim rstFluxoDespesas  As New ADODB.Recordset
                                         Dim cmdFluxoDespesas  As New ADODB.Command
                                         Let axSaldoInicial = Format(TxtSaldoInicial.Text, cMaskCurrency)
                                                                                  
                                         Set cmdFluxoReceitas.ActiveConnection = CnnConexao
                                             cmdFluxoReceitas.CommandText = "SP_FluxoCaixaReceitas"
                                         Set rstFluxoReceitas = cmdFluxoReceitas.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                         
                                         With rstFluxoReceitas
                                             If .RecordCount > 0 Then .MoveFirst
                                             Do While Not .EOF
                                                    CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, DataRegistro, Vencimento, Estabelecimento, SubGrupo, Lancamento, Nota, ValorCredito, Debito, SaldoInicial) " & _
                                                                       "Values (" & EmpresaID & ", '" & Format(!DataCadastro, "dd/mm/yyyy") & "', '" & Format(!DataVencimento, "dd/mm/yyyy") & "', '" & !Nome & "', '" & !SubGrupo & "', " & !ID_Financas & ", '" & !NotaFiscal & "', " & Replace(!Valor, ",", ".") & ", 0, " & Replace(axSaldoInicial, ",", ".") & ")"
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
                                                    CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, DataRegistro, Vencimento, Estabelecimento, SubGrupo, Lancamento, Nota, ValorDebito, Debito, SaldoInicial) " & _
                                                                       "Values (" & EmpresaID & ", '" & Format(!DataCadastro, "dd/mm/yyyy") & "', '" & Format(!DataVencimento, "dd/mm/yyyy") & "', '" & !Nome & "', '" & !SubGrupo & "', " & !ID_Financas & ", '" & !NotaFiscal & "', " & Replace(!Valor, ",", ".") & ", 1, " & Replace(axSaldoInicial, ",", ".") & ")"
                                                    .MoveNext
                                             Loop
                                             .Close
                                         End With
                                         
                                         
                                         Dim rstFluxoDeCaixa  As New ADODB.Recordset
                                         Dim SqlViewFluxoDeCaixa  As String
                                         Dim PrimeiroLcto As Boolean
                                         Dim axSaldoAcumulado As Double
                                         Dim axSaldoInicialLcto As Double
                                         Dim IDBalanco As Long
                                         
                                         SqlViewFluxoDeCaixa = "Select * From Temp_Relatorio order by Vencimento, Lancamento "
                                         Set rstFluxoDeCaixa = CreateObject("ADODB.RecordSet")
                                         Set rstFluxoDeCaixa.ActiveConnection = CnnConexao
                                         rstFluxoDeCaixa.Open SqlViewFluxoDeCaixa, , adOpenKeyset, adCmdTable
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
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "rptFluxoDeCaixa.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "VENDAS"
                                         Let Formula = "not {PDV_Vendas.FlagExclusao} "
                                         Let Formula = Formula & "and {PDV_Vendas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "PDV_Vendas"
                                         Let KeyEstrangeira(0) = "ID_PDVVendas"
                                         Let CrystalStructure = "Rel_Pedidos.rpt"
                                         Let FlagOrderByReport = False
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "VENDAS POR CLIENTE"
                                         Let Formula = "not {PDV_Vendas.FlagExclusao} "
                                         Let Formula = Formula & "and {PDV_Vendas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "PDV_Vendas"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         If ComForma.Text = "Analitico" Then
                                             Let CrystalStructure = "Rel_PedidosPorClienteAnalitico.rpt"
                                         Else
                                             Let CrystalStructure = "Rel_PedidosPorCliente.rpt"
                                         End If
                                         Let FlagOrderByReport = False
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "VENDAS POR PRODUTO"
                                        Let Formula = "not {PDV_VendasItens.FlagExclusao} "
                                         Let Formula = Formula & "and {PDV_VendasItens.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "PDV_VendasItens"
                                         Let KeyEstrangeira(0) = "ID_Produto"
                                         Let CrystalStructure = "rptVendasPorProduto.rpt"
                                         Let FlagOrderByReport = False
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "VENDAS POR CLIENTE - ANALITICO"
                                         Let Formula = "not {PDV_Vendas.FlagExclusao} "
                                         Let Formula = Formula & "and {PDV_Vendas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "PDV_Vendas"
                                         Let KeyEstrangeira(0) = "ID_Cliente"
                                         If ComForma.Text = "Analitico" Then
                                             Let CrystalStructure = "Rel_PedidosPorClienteAnalitico.rpt"
                                         Else
                                             Let CrystalStructure = "Rel_PedidosPorCliente.rpt"
                                         End If
                                         Let FlagOrderByReport = False
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "ORÇAMENTOS POR CLIENTE"
                                         Let Formula = "not {Vendas_Orcamento.FlagExclusao} "
                                         Let Formula = Formula & "and {Vendas_Orcamento.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Vendas_Orcamento"
                                         Let KeyEstrangeira(0) = "ID_Orcamento"
                                         Let CrystalStructure = "Rel_OrçamentosPorCliente.rpt"
                                         Let FlagOrderByReport = False
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "FECHAMENTO FINANCEIRO"
                                         Let Formula = "not {PDV_Caixa.FlagExclusao} "
                                         Let Formula = Formula & "and {PDV_Caixa.DataFinalOperacao} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "PDV_Caixa"
                                         Let KeyEstrangeira(0) = "ID_Caixa"
                                         Let CrystalStructure = "rptFechamento.rpt"
                                         Let FlagOrderByReport = False
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                  Case "FECHAMENTO FINANCEIRO DIARIO"
                                         Let Formula = "not {PDV_Caixa.FlagExclusao} "
                                         Let Formula = Formula & "and {PDV_Caixa.DataFinalOperacao} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "PDV_Caixa"
                                         Let KeyEstrangeira(0) = "ID_Caixa"
                                         Let CrystalStructure = "rptFechamentoDiario.rpt"
                                         Let FlagOrderByReport = False
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 Case "LANÇAMENTOS NO CAIXA"
                                         Let Formula = "not {PDV_Lancamento.FlagExclusao} "
                                         Let Formula = Formula & "and {PDV_Lancamento.DataVencimento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "PDV_Lancamento"
                                         Let KeyEstrangeira(0) = "ID_Lancamento"
                                         Let CrystalStructure = "rptLancamentosNoCaixa.rpt"
                                         Let FlagOrderByReport = False
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 
                                 Case "PRODUTOS EM ESTOQUE MINIMO"
                                         Let Formula = "not {PDV_Cadastro_Produtos.Servico} and not {PDV_Cadastro_Produtos.FlagExclusao} and {PDV_Cadastro_Produtos.EstoqueMinimo} <= ({PDV_Cadastro_Produtos.Entradas} - {PDV_Cadastro_Produtos.Saidas}) "
                                         Let TableInToReport = "PDV_Cadastro_Produtos"
                                         Let KeyEstrangeira(0) = "ID_Produtos"
                                         Let CrystalStructure = "Rel_EstoqueMinimo.rpt"
                                 Case "PRODUTOS MAIS VENDIDOS"
                                         Let Formula = "not {PDV_VendasItens.FlagExclusao}"
                                         'não está gravando a data no PDV_VendasItens por isso nao está pegando por data
                                         'corrigir
                                        'Let Formula = Formula & "and {PDV_VendasItens.Data} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                        '                         CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "PDV_VendasItens"
                                         Let KeyEstrangeira(0) = "ID_Produtos"
                                         Let CrystalStructure = "Rel_ProdutosMaisVendidos.rpt"
                               
                                 Case "ETIQUETAS DE CODIGO DE BARRA"
                                         Dim Count As Integer
                                         Dim CountCodigo As Integer
                                         Let CountCodigo = 1
                                         Let CountTotal = 0
                                         Let Formula = ""
                                         CnnConexao.Execute "Delete * from Temp_Relatorio"
                                         
                                         Dim SqlViewTempRelatorio As String
                                         
                                         Let SqlViewTempRelatorio = "Select * from Temp_Relatorio "
                                                
                                         Set rstTempRelatorio = CreateObject("ADODB.RecordSet")
                                         Set rstTempRelatorio.ActiveConnection = CnnConexao
                                         rstTempRelatorio.Open SqlViewTempRelatorio, , adOpenKeyset, adCmdTable
                                         
                                         For Count = 0 To TxtQuantidade.Text - 1
                                                'Let Formula = "not {PDV_Cadastro_Produtos.FlagExclusao}"
                                                'pCrystalReport.RecordSelectionFormula = Formula
                                                If Trim(ListSelecionado(CountSelecionado).List(CountSelecionado)) = "TODOS..." Then
                                                        CnnConexao.Execute "Insert into Temp_Relatorio (ID_Produto) " & _
                                                                           "Select ID_Produto from PDV_Cadastro_Produtos where not PDV_Cadastro_Produtos.FlagExclusao"
                                                                           
                                                Else
                                                    For CountTotal = 0 To ListSelecionado(CountSelecionado).ListCount - 1
                                                        If ListSelecionado(CountSelecionado).ItemData(CountTotal) > 0 Then
                                                        CnnConexao.Execute "Insert into Temp_Relatorio (ID_Produto) " & _
                                                                           "Values (" & ListSelecionado(CountSelecionado).ItemData(CountTotal) & ")"
                                                                                        
                                                       End If
                                                    Next
                                                    rstTempRelatorio.Requery
                                                 
                                                End If
                                                
                                         Next
                                         'Let Formula = "not {PDV_Cadastro_Produtos.FlagExclusao}"
                                         'Let TableInToReport = "PDV_Cadastro_Produtos"
                                         'Let KeyEstrangeira(0) = "ID_Produto"
                                         
                                         Let Formula = "not {Temp_Relatorio.FlagExclusao}"
                                         Let TableInToReport = "Temp_Relatorio"
                                         Let CrystalStructure = "EtiquetasQuivis2.rpt"
                                         Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & CrystalStructure)
                                         Set pCrystalDatabase = pCrystalReport.Database
                                         Set pCrystalDatabaseTables = pCrystalDatabase.Tables
                                         For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                                                pCrystalDatabaseTable.Location = IniPathDataBase
                                         Next
                                         
                                         pCrystalReport.RecordSelectionFormula = Formula
                                         ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                                         ToolsIimpression.Caption = Me.Caption
                                         ToolsIimpression.CRViewerRelatorios.ViewReport
                                         ToolsIimpression.ZOrder
                                         
                                         Exit Sub
                                         
                                   Case "ESTOQUE ATUAL"
                                         Let Formula = "not {PDV_Cadastro_Produtos.FlagExclusao}"
                                         Let TableInToReport = "PDV_Cadastro_Produtos"
                                         Let KeyEstrangeira(0) = "ID_Produto"
                                         Let CrystalStructure = "rptEstoqueAtual.rpt"
                                         Let FlagOrderByReport = False
                                         
                                    Case "ESTOQUE ATUAL VALORIZADO"
                                         Let Formula = "not {PDV_Cadastro_Produtos.FlagExclusao}"
                                         Let TableInToReport = "PDV_Cadastro_Produtos"
                                         Let KeyEstrangeira(0) = "ID_Produto"
                                         Let CrystalStructure = "rptEstoqueAtualValorizado.rpt"
                                         Let FlagOrderByReport = False
                                         
                                     Case "GRÁFICO MENSAL DE VENDAS"
                                         
                                         CnnConexao.Execute "Delete * from Temp_Relatorio"
                                         
                                         Let SqlViewTempRelatorio = "Select * from Temp_Relatorio "
                                                
                                         Set rstTempRelatorio = CreateObject("ADODB.RecordSet")
                                         Set rstTempRelatorio.ActiveConnection = CnnConexao
                                         rstTempRelatorio.Open SqlViewTempRelatorio, , adOpenKeyset, adCmdTable
                                         
                                         
                                         Set cmdTempRelatorio.ActiveConnection = CnnConexao
                                              cmdTempRelatorio.CommandText = "SP_ReturnVendasPorMes"
                                         Set rstTemp = cmdTempRelatorio.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                         
                                         With rstTemp
                                              If .RecordCount > 0 Then .MoveFirst
                                              Do While Not .EOF
                                                 CnnConexao.Execute "Insert into Temp_Relatorio (Mes, AcumulaDoMes ) " & _
                                                                    "Values ('" & !Mes & "/" & !Ano & "', " & Replace(!TotalMes, ",", ".") & ")"
                                                 .MoveNext
                                              Loop
                                              rstTempRelatorio.Requery
                                         End With
                                         
                                         Let Formula = "not {Temp_Relatorio.FlagExclusao} "
                                         
                                         Let TableInToReport = "Temp_Relatorio"
                                         Let KeyEstrangeira(0) = "Mes"
                                         Let CrystalStructure = "rptGraficoDeVendas.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                  Case "GRÁFICO VENDAS POR HORA"
                                         
                                         CnnConexao.Execute "Delete * from Temp_Relatorio"
                                         
                                         Let SqlViewTempRelatorio = "Select * from Temp_Relatorio "
                                                
                                         Set rstTempRelatorio = CreateObject("ADODB.RecordSet")
                                         Set rstTempRelatorio.ActiveConnection = CnnConexao
                                         rstTempRelatorio.Open SqlViewTempRelatorio, , adOpenKeyset, adCmdTable
                                         
                                         
                                         Set cmdTempRelatorio.ActiveConnection = CnnConexao
                                              cmdTempRelatorio.CommandText = "SP_ReturnVendasPorHora"
                                         Set rstTemp = cmdTempRelatorio.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                                         
                                         With rstTemp
                                              .MoveFirst
                                              Do While Not .EOF
                                                 CnnConexao.Execute "Insert into Temp_Relatorio (Mes, AcumuladoMes ) " & _
                                                                    "Values ('" & !Hora & " hs', " & Replace(!TotalHora, ",", ".") & ")"
                                                 .MoveNext
                                              Loop
                                              rstTempRelatorio.Requery
                                         End With
                                         
                                         Let Formula = "not {Temp_Relatorio.FlagExclusao} "
                                         
                                         Let TableInToReport = "Temp_Relatorio"
                                         Let KeyEstrangeira(0) = "Mes"
                                         Let CrystalStructure = "rptGraficoDeVendasPorHora.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                      
                                    Case "COMISSÕES DE VENDEDORES"
                                       
                                         Let Formula = "not {PDV_VENDAS.FlagExclusao} "
                                         Let Formula = Formula & "and {PDV_VENDAS.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "PDV_VENDAS"
                                         Let KeyEstrangeira(0) = "Operador"
                                         Let CrystalStructure = "RptComissoesVendedores.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                    Case "VENDAS COM CREDIARIO"
                                         Let Formula = "not {PDV_VENDAS.FlagExclusao} and {PDV_VENDAS.ValorCrediario} > 0 "
                                         Let Formula = Formula & "and {PDV_VENDAS.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "PDV_VENDAS"
                                         Let KeyEstrangeira(0) = "ID_CLIENTE"
                                         Let CrystalStructure = "RptVendasComCrediario.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                    
                                    Case "MOVIMENTAÇÃO DE PRODUTOS"
                                         Let Formula = "not {PDV_Cadastro_Produtos.FlagExclusao} and not {PDV_VendasItens.FlagExclusao}"
                                         Let Formula = Formula & "and {PDV_VendasItens.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "PDV_VendasItens"
                                         Let KeyEstrangeira(0) = "ID_Produto"
                                         Let CrystalStructure = "rptEstoqueMovimentacao.rpt"
                                         Let FlagOrderByReport = False
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                 
                                         
                                    'Cheques Emitidos (Despesas)
                                    Case "CHEQUES EMITIDOS"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagOperacao}"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "rptChequesEmitidos.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                         
                                   Case "CHEQUES PAGOS"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagOperacao}"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataPagamento} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "rptChequesPagos.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                     Case "CHEQUES A PAGAR"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagOperacao} and {Financeiro_Financas.ValorPago}=0 "
                                         Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "rptChequesAPagar.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                      Case "CHEQUES POR FORNECEDOR"
                                         Let Formula = "not {Financeiro_Financas.FlagExclusao} and not {Financeiro_Financas.FlagOperacao}"
                                         Let Formula = Formula & "and {Financeiro_Financas.DataCadastro} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & CStr(Day(actDateEndBegin.Text)) & ")"
                                         Let TableInToReport = "Financeiro_Financas"
                                         Let KeyEstrangeira(0) = "ID_Estabelecimento"
                                         Let FlagOrderByReport = False
                                         Let CrystalStructure = "rptChequesPorFornecedor.rpt"
                                         Let AxObservacao = "Periodo de " & actDateBegin.Text & " a " & actDateEndBegin.Text
                                   
                                 Case Else
                                        GoTo GoSSTart
                        End Select
                         S_Message "Configurando Relatório..."
                        ProgressBarReport.Visible = True
                                    
        S_Message "Selecionando Filtro..."
                       For CountSelecionado = 0 To ListSelecionado.Count - 1
                            Let CountTotal = 0
                            If ListSelecionado(CountSelecionado).List(0) <> vbNullString Then
                               If Right$(Formula, 3) <> "and" Then Let Formula = Formula & " and ({"
                               If Trim(ListSelecionado(CountSelecionado).List(CountSelecionado)) = "TODOS..." Then Exit For
                                   ProgressBarReport.Max = IIf(ListSelecionado(CountSelecionado).ListCount < 10, 10, ListSelecionado(CountSelecionado).ListCount - 1)
                                   For CountTotal = 0 To ListSelecionado(CountSelecionado).ListCount - 1
                                        If ListSelecionado(CountSelecionado).ItemData(CountTotal) > 0 Then
                                           If UCase(aSearch) = "ORÇAMENTOS POR ATENDENTE" Or InStr(1, UCase(aSearch), "COMISSÕES DE VENDEDORES") Then
                                                Let Formula = Formula & TableInToReport & "." & KeyEstrangeira(CountSelecionado) & "}= '" & ListSelecionado(CountSelecionado).List(CountTotal) & "' or {"
                                           Else
                                                Let Formula = Formula & TableInToReport & "." & KeyEstrangeira(CountSelecionado) & "}=" & ListSelecionado(CountSelecionado).ItemData(CountTotal) & " or {"
                                           End If
                                        End If
                                        ProgressBarReport.Value = IIf(CountTotal = 0, 1, CountTotal)
                                   Next
                                   ProgressBarReport.Visible = False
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
                        ProgressBarReport.Visible = False
        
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
                        
                        'If UCase(aSearch) = "FECHAMENTO FINANCEIRO" Then
                        '    Set pCrystalSubReport = pCrystalReport.OpenSubreport("Rel_Sangria")
                        '    pCrystalSubReport.RecordSelectionFormula = "not {Eventos_Sangria.FlagExclusao} " & _
                        '                                               " and {Eventos_Sangria.Data} in Cdate(" & CStr(Year(actDateBegin.Text)) & "," & CStr(Month(actDateBegin.Text)) & "," & _
                        '                                               CStr(Day(actDateBegin.Text)) & ") to CDate(" & _
                        '                                               CStr(Year(actDateEndBegin.Text)) & "," & CStr(Month(actDateEndBegin.Text)) & "," & _
                        '                                               CStr(Day(actDateEndBegin.Text)) & ")"
                        '    For Each pCrystalDatabaseTable In pCrystalSubReport.Database.Tables
                        '        pCrystalDatabaseTable.Location = IniPathDataBase
                        '    Next
                        'End If
                        If FlagOrderByReport Then
                            Set crxDataBaseField = pCrystalReport.Database.Tables.Item(1).Fields.GetItemByName(ComOrdem.Text)
                            pCrystalReport.RecordSortFields.Item(1).Field = crxDataBaseField
                            pCrystalReport.RecordSortFields.Item(1).SortDirection = crAscendingOrder
                        End If
                        'Set crxDataBaseField = CrxReport.Database.Tables.Item(1).Fields.Item(5)
                        'Set crxDatabaseField1 = CrxReport.Database.Tables.Item(1).Fields.Item(2)
                        'CrxReport.RecordSortFields.Item(1).Field = crxDataBaseField
                        'CrxReport.RecordSortFields.Item(2).Field = crxDataBaseField1

        S_Message "Disparando o Relatório"
                        If FlagWheelFoot Then
                           'pCrystalReport.FormulaFields.GetItemByName("Propaganda").Text = "'" & IniReportParameterMarketing & "'"
                           If AxObservacao <> vbNullString Then
                                pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & AxObservacao & "'"
                           Else
                                pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & IniReportParameterObservation & "'"
                           End If
                           pCrystalReport.FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", vbNullString)
                           pCrystalReport.FormulaFields.GetItemByName("FlagImagem").Text = IIf(IniReportEffectDisplayLogotipo, "'True'", vbNullString)
                           'Set Picture1.FormattedPicture = LoadPicture("path_do_arquivo")
                           'If FlagDateReport Then pCrystalReport.FormulaFields.GetItemByName("Periodo").Text = "'De " & actDateBegin.Text & " a " & actDateBegin.Text & "'"
                        End If
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.Caption = Me.Caption
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        ToolsIimpression.ZOrder
                        
        S_EndOFMessage
        Exit Sub

GoSSTart:
        If Not SSTabReport.Enabled Then SSTabReport.Tab = 0
        TreeViewReport.SetFocus
        S_EndOFMessage
End Sub

Private Sub SLoadListCustomers(argNumberList As Integer)
        Dim CountForBar As Integer

        S_Message "Carregando Listas..."
                        With rstReport
                               If .RecordCount > 0 Then .MoveLast: .MoveFirst
                                   ListEscolher(argNumberList).Clear
                                   ListSelecionado(argNumberList).Clear
 
                                   If .RecordCount = 0 Then Exit Sub
                                   Let CountForBar = 0
                                   ListEscolher(argNumberList).AddItem " TODOS..."
                                   Do While Not .EOF
                                            'If TreeViewReport.Nodes.Count = 0 Then Exit Do
                                             ListEscolher(argNumberList).AddItem .Fields(Val(pToReportOption(argNumberList, 1)))
                                             ListEscolher(argNumberList).ItemData(ListEscolher(argNumberList).NewIndex) = .Fields(0)
                                             .MoveNext
                                   Loop
                          End With
                          ListEscolher(argNumberList).OLEDropMode = 1
        S_EndOFMessage
End Sub

Private Sub SNos()
        S_Message "Carregando a árvore..."
                TreeViewReport.Nodes.Clear
                Set TreeViewReport.ImageList = imageReport

                If Trim(pToReportOption(0, 1)) = vbNullString Then
                    'Criando root
                    Set Nos = TreeViewReport.Nodes.Add(, , , "Empresas", "iRelatorio"): Nos.Tag = "Empresas"
                    Set Nos = TreeViewReport.Nodes.Add(, , , "Clientes", "iRelatorio"): Nos.Tag = "Clientes"
                Else
                   Select Case pToReportOption(0, 0)
                          Case "Empresa"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Empresas]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Empresas", "iListagem")
                          Case "Clientes"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Clientes]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Clientes", "iListagem")
                          Case "Bancos"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Bancos]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Bancos", "iListagem")
                          Case "Fornecedor"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Fornecedor]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Fornecedor", "iListagem")
                          Case "Grupo"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Grupos]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Grupos e SubGrupos", "iListagem")
                          Case "ContasAReceber"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Contas a Receber]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "a Receber", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "a Receber por Banco", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "a Receber por Cliente", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "a Receber por Grupo e SubGrupo", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Recebidas", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Recebidas por Banco", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Recebidas por Cliente", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Recebidas por Grupo e SubGrupo", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Posição de Clientes", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Fluxo de Caixa", "iListagem")
                                 
                          Case "Recebimentos"
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Recebidas", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Recebidas por Cliente", "iListagem")
                          
                          Case "ContasAPagar"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Contas A Pagar]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "A Pagar", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "A Pagar por Fornecedor", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "A Pagar por Grupo e SubGrupo", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pagas e A Pagar", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pagas e A Pagar por Grupo e SubGrupo", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pagas", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pagas por Grupo e SubGrupo", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pagas por Fornecedor", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Posição de Fornecedores", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Cheques Emitidos", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Cheques Pagos", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Cheques A Pagar", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Cheques Por Fornecedor", "iListagem")
                                 
                          Case "Transferências"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Transferências]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Transferências", "iListagem")
                                 
                         Case "Pedidos"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Pedidos]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pedidos", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Pedidos por Cliente", "iListagem")
                         
                         Case "Gerencial"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Gerencial]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Fechamento Financeiro", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Fechamento Financeiro Diario", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Lançamentos No Caixa", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Produtos Mais Vendidos", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Produtos em Estoque Minimo", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Vendas", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Vendas Por Cliente", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Vendas Por Produto", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Vendas com Crediario", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Clientes Sem Compras", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Comissões de Vendedores", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Estoque Atual", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Estoque Atual Valorizado", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Gráfico Mensal de Vendas", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Gráfico Vendas por Hora", "iListagem")
                                 
                                 
                        Case "ControleCheques"
                                 Set Nos = TreeViewReport.Nodes.Add(, , , "[Controle de Cheques]", "iRelatorio")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Controle de Cheques", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Controle de Cheques por Cliente", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Cheques Depositados", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Cheques a Receber", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Cheques a Receber por Cliente", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Cheques Recebidos", "iListagem")
                                 Set nodx = TreeViewReport.Nodes.Add(Nos, tvwChild, , "Cheques Recebidos por Cliente", "iListagem")
                         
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
        If KeyAscii = vbKeyReturn Then SStart LabelTitulo.Caption
End Sub

Private Sub actDateEndBegin_LostFocus()
        actDateEndBegin.BackColor = IniColorLostFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub mcroundbuttonReport_Click(Index As Integer)
        Dim FlagValidade As Boolean

        Let FlagValidade = True

        Select Case Index
                 Case 3
                         If mcroundbuttonReport(Index).Caption = "Iniciar" Then
                            SStart LabelTitulo.Caption
                            Exit Sub
                         Else
                            If (SSTabReport.Tab + 1) < SSTabReport.Tabs Then
                               SSTabReport.Tab = SSTabReport.Tab + 1
                               If SSTabReport.Tab = (ListEscolher.Count - 1) Then
                                  mcroundbuttonReport(Index).Caption = "Iniciar": SButtonIcon "Iniciar"
                               End If
                               If SSTabReport.Tab > 0 Then mcroundbuttonReport(1).Visible = True
                               ListEscolher(SSTabReport).SetFocus
                            End If
                         End If
                 Case 2
                         If SSTabReport.Tab > 0 Then
                            SSTabReport.Tab = SSTabReport.Tab - 1
                            If SSTabReport.Tab = 0 Then mcroundbuttonReport(1).Visible = True
                            If SSTabReport.Tab < (ListEscolher.Count - 1) Then
                               mcroundbuttonReport(0).Caption = "Avançar": SButtonIcon "Avancar"
                               mcroundbuttonReport(0).Enabled = True
                            End If
                            ListEscolher(SSTabReport).SetFocus
                         End If
                 Case 1
                         Unload Me
         End Select
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
                 Case vbKeyF4
                         SStart LabelTitulo.Caption
                 Case vbKeyF6
                        If FlagNavegarEntreLists Then
                           ListEscolher(SSTabReport.Tab).SetFocus
                           If ListEscolher(SSTabReport.Tab).ListCount > 0 Then ListEscolher(SSTabReport.Tab).ListIndex = 0
                           Let FlagNavegarEntreLists = False
                        Else
                           ListSelecionado(SSTabReport.Tab).SetFocus
                           If ListSelecionado(SSTabReport.Tab).ListCount > 0 Then ListSelecionado(SSTabReport.Tab).ListIndex = 0
                           Let FlagNavegarEntreLists = True
                       End If
                 Case vbKeyF8
                        SToNew
                 Case vbKeyEscape
                        SToExit
                 Case vbKeyInsert
                         If FlagNavegarEntreBusca Then
                            ListEscolher(SSTabReport.Tab).SetFocus
                            Let FlagNavegarEntreBusca = False
                         Else
                             txtBusca(SSTabReport.Tab).SetFocus
                             Let FlagNavegarEntreBusca = True
                         End If
                 Case vbKeyControl
                         If SSTabReport.Tabs - 1 >= SSTabReport.Tab + 1 Then
                            If SSTabReport.TabVisible(SSTabReport.Tab + 1) Then
                               SSTabReport.Tab = Choose(SSTabReport.Tab + 1, 1, 0)
                               mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                               ListEscolher(SSTabReport.Tab).SetFocus
                           End If
                        Else
                           SSTabReport.Tab = 0
                           mcroundbuttonReport(0).Caption = "Avançar": SButtonIcon "Avancar"
                           ListEscolher(SSTabReport.Tab).SetFocus
                        End If
        End Select
End Sub

Private Sub Form_Load()
       
        'On Error GoTo errGoForm_Load
        
        Dim CountForSSTab As Integer
        Dim TabelaE As String
        Dim CountForArray As Integer
        Dim CountFor As Integer
        Dim CountSSTab As Integer
        Dim TablesDB As New ADOX.Table
        Dim ColumnFields As New ADOX.Column
        Dim FlagPrimeiraCarga As Boolean

        S_Message "Inicionando janela de Relatórios..."
                        S_CentralizaWin PDVRetaguarda, EventosReport, 800
                       'If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                        Me.Caption = Me.Caption & " - " & pAtivarRelatorio
                        S_BackColor Me
                        Show
                      
        S_Message "Configura progresso"
                        'StatusBarShotCut.Panels(4).Alignment = sbrCenter
                        ScaleMode = vbPixels
                
                        With ProgressBarReport
                               '.Height = StatusBarShotCut.Height - 2
                               .Appearance = ccFlat
                               .ZOrder vbBringToFront
                        End With

        S_Message "Travas as abas..."
                        'configuração do botão
                        Let ButtonLeftAndRight = 0
                        mcroundbuttonReport(1).Visible = False
                        mcroundbuttonReport(0).Enabled = False
                        mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                        
                        'configuração das Abas
                        SSTabReport.Tab = 0
                        For CountForSSTab = 0 To SSTabReport.Tabs - 1
                             SSTabReport.TabCaption(CountForSSTab) = vbNullString
                             SSTabReport.TabVisible(CountForSSTab) = False
                        Next
                        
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
                        
                        'configuração da datas
                        actDateBegin.Text = IIf(IniToShowDatesAutomatic, "01/01/" & Right(Date, 4), vbNullString)
                        actDateEndBegin.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
        
        S_Message "Abrindo Abas..."
                        For CountSSTab = 0 To SSTabReport.Tabs - 1
                             ListEscolher(CountSSTab).Visible = False
                             ListSelecionado(CountSSTab).Visible = False
                             LabelEscolher(CountSSTab).Visible = False
                             LabelSelecionado(CountSSTab).Visible = False
                             txtBusca(CountSSTab).Visible = False
                             SSTabReport.TabVisible(CountSSTab) = False
                        Next
                        mcroundbuttonReport(0).Enabled = False
                        FrameSaldoInicial.Visible = False
        S_Message "Criando árvores de Listagens..."
                        Set TreeViewReport.ImageList = imageReport
                        SNos
                        TreeViewReport.SetFocus

        S_EndOFMessage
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
        On Error GoTo GoForm_QuerUnload

        Let pAtivarRelatorio = vbNullString

        rstReport.Close

GoForm_QuerUnload:
            Resume Next
End Sub

Private Sub Form_Resize()
           'With StatusBarShotCut
           '       ProgressBarReport.Move .Panels(4).Left, .Top + 2, .Panels(4).Width
           'End With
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

Private Sub ListEscolher_OLEDragDrop(Index As Integer, Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
        Dim strList As String
        Dim CountItem As Integer

        If Not Data.GetFormat(vbCFText) Then GoTo GoListEscolher_OleDragDop
        strList = Data.GetData(vbCFText)
        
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

Private Sub ListEscolher_OLEStartDrag(Index As Integer, Data As DataObject, AllowedEffects As Long)
          AllowedEffects = vbDropEffectMove
          Data.SetData ListEscolher(Index)
End Sub

Private Sub ListSelecionado_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
          ListSelecionado(Index).OLEDrag
End Sub

Private Sub ListSelecionado_OLEDragDrop(Index As Integer, Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
        Dim strList As String
        Dim CountItem As Integer

        If Not Data.GetFormat(vbCFText) Then Exit Sub
        strList = Data.GetData(vbCFText)
        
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

Private Sub ListSelecionado_OLEStartDrag(Index As Integer, Data As DataObject, AllowedEffects As Long)
        AllowedEffects = vbDropEffectMove
        Data.SetData ListSelecionado(Index)
End Sub

Private Sub SSTabReport_Click(PreviousTab As Integer)
          ListEscolher(SSTabReport.Tab).Visible = SSTabReport.TabVisible(SSTabReport.Tab)
          ListSelecionado(SSTabReport.Tab).Visible = SSTabReport.TabVisible(SSTabReport.Tab)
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

Private Sub TreeViewReport_GotFocus()
           'tooButtom.Buttons(1).Enabled = False
           mcroundbuttonReport(0).Enabled = False
End Sub

Private Sub TreeViewReport_KeyPress(KeyAscii As Integer)
        Dim CountForSSTab As Integer
        
        If KeyAscii = vbKeyReturn Then
           Select Case LabelTitulo.Caption
                    Case "Empresas": Let CrystalStructure = "Lis_Empresas"
                    Case "Clientes": Let CrystalStructure = "Lis_Clientes"
                    Case "Clientes por Representante": Let CrystalStructure = "Lis_ClientesRepresentante"
                    Case "Bancos": Let CrystalStructure = "Lis_Bancos"
                    Case "Fornecedor": Let CrystalStructure = "Lis_Fornecedor"
                    Case "Grupos": Let CrystalStructure = "Lis_Grupos"
                    Case "Grupos e SubGrupos": Let CrystalStructure = "Lis_GruposSubGrupos"
                    Case "Agencia": Let CrystalStructure = "Lis_Agencia"
                    Case "Agencia e Conta": Let CrystalStructure = "Lis_AgenciaEConta"
           End Select
           
           SSTabReport.TabVisible(0) = True
           ListEscolher(0).SetFocus
           'tooButtom.Buttons(1).Enabled = True
           mcroundbuttonReport(0).Enabled = True
        End If
End Sub

Private Sub TreeViewReport_NodeClick(ByVal Node As MSComctlLib.Node)
          On Error Resume Next
          Dim FlagON As Boolean
          Dim CountForAbas As Integer
          
          'Fechado todas as Abas
          For CountForAbas = 0 To SSTabReport.Tabs - 1
               SSTabReport.TabVisible(CountForAbas) = False
               ListEscolher(CountForAbas).Visible = False
               ListSelecionado(CountForAbas).Visible = False
               LabelEscolher(CountForAbas).Visible = False
               LabelSelecionado(CountForAbas).Visible = False
               txtBusca(CountForAbas).Visible = False
               
          Next
           FrameSaldoInicial.Visible = False
           FrameVctoOuEmissao.Visible = False
           
           Let FlagON = True
           ListEscolher(0).Visible = True
           ListSelecionado(0).Visible = True
           LabelEscolher(0).Visible = True
           LabelSelecionado(0).Visible = True
           FrameQuantidade.Visible = False
           FrameModeList.Visible = False
           FrameOrderBy.Visible = False
           txtBusca(0).Visible = True
           SSTabReport.TabVisible(0) = True
           
          'Libera somente as abas permitidas
           Select Case Node
                   Case "Empresas"
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                           Let FlagON = True
                           LabelTitulo.Caption = Node
                   Case "Clientes"
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                           Let FlagON = True
                           LabelTitulo.Caption = Node
                    Case "Transportadora"
                           Let FlagON = True
                           LabelTitulo.Caption = Node
                   Case "Bancos"
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                           Let FlagON = True
                           LabelTitulo.Caption = Node
                   Case "Fornecedor"
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                           Let FlagON = True
                           LabelTitulo.Caption = Node
                   Case "Grupos", "Grupos e SubGrupos"
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                           Let FlagON = True
                           LabelTitulo.Caption = Node
                   Case "a Receber"
                           If Not F_Password(IDUsuario, "Opcoes_71") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           txtBusca(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           FrameVctoOuEmissao.Visible = True
                           FRecarregaList "ContasAReceber"
                           SSTabReport.TabVisible(0) = True
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "a Receber por Banco"
                          If Not F_Password(IDUsuario, "Opcoes_72") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           ListEscolher(1).Visible = True
                           ListSelecionado(1).Visible = True
                           LabelEscolher(1).Visible = True
                           LabelSelecionado(1).Visible = True
                           txtBusca(1).Visible = True
                           FRecarregaList "Bancos"
                           SSTabReport.TabVisible(1) = True
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Avançar": SButtonIcon "Iniciar"
                   Case "a Receber por Cliente"
                           If Not F_Password(IDUsuario, "Opcoes_73") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           FRecarregaList "ContasAReceber"
                           SSTabReport.TabVisible(0) = True
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "a Receber por Grupo e SubGrupo"
                           If Not F_Password(IDUsuario, "Opcoes_74") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           
                           ListEscolher(1).Visible = True
                           ListSelecionado(1).Visible = True
                           LabelEscolher(1).Visible = True
                           LabelSelecionado(1).Visible = True
                           txtBusca(1).Visible = True
                           SSTabReport.TabVisible(1) = True
                           
                           FRecarregaList "SubGrupo"
                           SSTabReport.Caption = "SubGrupos"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "Posição de Clientes"
                           If Not F_Password(IDUsuario, "Opcoes_79") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           FRecarregaList "ContasAReceber"
                           SSTabReport.TabVisible(0) = True
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                    Case "Recebidas"
                          If Not F_Password(IDUsuario, "Opcoes_75") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           FRecarregaList "ContasAReceber"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "Recebidas por Banco"
                           If Not F_Password(IDUsuario, "Opcoes_76") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           ListEscolher(1).Visible = True
                           ListSelecionado(1).Visible = True
                           LabelEscolher(1).Visible = True
                           LabelSelecionado(1).Visible = True
                           txtBusca(1).Visible = True
                           FRecarregaList "Bancos"
                           SSTabReport.TabVisible(1) = True
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Avançar": SButtonIcon "Iniciar"
                    Case "Recebidas por Cliente"
                           If Not F_Password(IDUsuario, "Opcoes_77") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           FRecarregaList "ContasAReceber"
                           SSTabReport.TabVisible(0) = True
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "Recebidas por Grupo e SubGrupo"
                           If Not F_Password(IDUsuario, "Opcoes_78") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           
                           ListEscolher(1).Visible = True
                           ListSelecionado(1).Visible = True
                           LabelEscolher(1).Visible = True
                           LabelSelecionado(1).Visible = True
                           txtBusca(1).Visible = True
                           SSTabReport.TabVisible(1) = True
                           FRecarregaList "SubGrupo"
                           SSTabReport.Caption = "SubGrupos"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                           
                   Case "Recebidas e Não Recebidas"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAReceber"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "Pagamentos e Recebimentos"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           
                           ListEscolher(1).Visible = True
                           ListSelecionado(1).Visible = True
                           LabelEscolher(1).Visible = True
                           LabelSelecionado(1).Visible = True
                           txtBusca(1).Visible = True
                           SSTabReport.TabVisible(1) = True
                           FRecarregaList "ContasAReceber"
                           ListEscolher(2).Visible = True
                           ListSelecionado(2).Visible = True
                           LabelEscolher(2).Visible = True
                           LabelSelecionado(2).Visible = True
                           txtBusca(2).Visible = True
                           SSTabReport.TabVisible(2) = True
                           FrameModeList.Visible = False
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "Pagamentos e Recebimentos por SubGrupo"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           
                           ListEscolher(1).Visible = True
                           ListSelecionado(1).Visible = True
                           LabelEscolher(1).Visible = True
                           LabelSelecionado(1).Visible = True
                           txtBusca(1).Visible = True
                           SSTabReport.TabVisible(1) = True
                           
                           ListEscolher(2).Visible = True
                           ListSelecionado(2).Visible = True
                           LabelEscolher(2).Visible = True
                           LabelSelecionado(2).Visible = True
                           txtBusca(2).Visible = True
                           SSTabReport.TabVisible(2) = True
                           FrameModeList.Visible = True
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Avançar": SButtonIcon "Iniciar"
                   
                   Case "Pagas"
                           If Not F_Password(IDUsuario, "Opcoes_52") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAPagar"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
               
                     Case "Pagas por Grupo e SubGrupo"
                            If Not F_Password(IDUsuario, "Opcoes_54") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           
                           ListEscolher(1).Visible = True
                           ListSelecionado(1).Visible = True
                           LabelEscolher(1).Visible = True
                           LabelSelecionado(1).Visible = True
                           txtBusca(1).Visible = True
                           SSTabReport.TabVisible(1) = True
                           LabelTitulo.Caption = Node
                           FrameModeList.Visible = True
                           FrameVctoOuEmissao.Visible = True
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                           FRecarregaList "SubGrupo"
                           SSTabReport.Caption = "SubGrupos"
                           
                     Case "Pagas por Fornecedor"
                           If Not F_Password(IDUsuario, "Opcoes_53") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAPagar"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                           
                   Case "Pagas e A Pagar"
                            If Not F_Password(IDUsuario, "Opcoes_50") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = False
                           ListSelecionado(0).Visible = False
                           LabelEscolher(0).Visible = False
                           LabelSelecionado(0).Visible = False
                           txtBusca(0).Visible = False
                           SSTabReport.TabVisible(0) = True
                           
                           ListEscolher(1).Visible = False
                           ListSelecionado(1).Visible = False
                           LabelEscolher(1).Visible = False
                           LabelSelecionado(1).Visible = False
                           txtBusca(1).Visible = False
                           SSTabReport.TabVisible(1) = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           LabelTitulo.Caption = Node
                           FRecarregaList "ContasAPagar"
                           SSTabReport.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                           
                   Case "Pagas e A Pagar por Grupo e SubGrupo"
                           If Not F_Password(IDUsuario, "Opcoes_51") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = False
                           ListSelecionado(0).Visible = False
                           LabelEscolher(0).Visible = False
                           LabelSelecionado(0).Visible = False
                           txtBusca(0).Visible = False
                           SSTabReport.TabVisible(0) = True
                           
                           ListEscolher(1).Visible = False
                           ListSelecionado(1).Visible = False
                           LabelEscolher(1).Visible = False
                           LabelSelecionado(1).Visible = False
                           txtBusca(1).Visible = False
                           SSTabReport.TabVisible(1) = True
                           FrameModeList.Visible = True
                           FrameVctoOuEmissao.Visible = True
                           FrameOrderBy.Visible = False
                           LabelTitulo.Caption = Node
                           FRecarregaList "SubGrupo"
                           SSTabReport.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                           
                   Case "A Pagar"
                           If Not F_Password(IDUsuario, "Opcoes_47") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           'FrameOrderBy.Visible = True
                           
                           FrameVctoOuEmissao.Visible = True
                           ListEscolher(0).Clear
                           FRecarregaList "ContasAPagar"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   
                   Case "A Pagar por Banco"
                            If Not F_Password(IDUsuario, "Opcoes_52") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           
                           ListEscolher(1).Visible = True
                           ListSelecionado(1).Visible = True
                           LabelEscolher(1).Visible = True
                           LabelSelecionado(1).Visible = True
                           txtBusca(1).Visible = True
                           SSTabReport.TabVisible(1) = True
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Avançar": SButtonIcon "Iniciar"
                    
                   Case "A Pagar por Fornecedor"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FrameVctoOuEmissao.Visible = True
                           FRecarregaList "ContasAPagar"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "A Pagar por Grupo e SubGrupo"
                           If Not F_Password(IDUsuario, "Opcoes_48") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           
                           ListEscolher(1).Visible = True
                           ListSelecionado(1).Visible = True
                           LabelEscolher(1).Visible = True
                           LabelSelecionado(1).Visible = True
                           txtBusca(1).Visible = True
                           SSTabReport.TabVisible(1) = True
                           FrameModeList.Visible = True
                           FrameVctoOuEmissao.Visible = True
                           LabelTitulo.Caption = Node
                           FRecarregaList "SubGrupo"
                           SSTabReport.Caption = "SubGrupos"
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                  Case "Posição de Fornecedores"
                          If Not F_Password(IDUsuario, "Opcoes_55") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAPagar"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                Case "Fluxo de Caixa"
                           Let FlagON = True
                           FrameSaldoInicial.Visible = True
                           ListEscolher(0).Visible = True
                           TxtSaldoInicial.SetFocus
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = False
                           'FRecarregaList "ContasAPagar"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                 Case "Cheques Emitidos"
                           If Not F_Password(IDUsuario, "Opcoes_55") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAPagar"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                 
                  Case "Cheques Pagos"
                           If Not F_Password(IDUsuario, "Opcoes_55") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAPagar"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                  
                   Case "Cheques A Pagar"
                           If Not F_Password(IDUsuario, "Opcoes_55") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAPagar"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   
                   Case "Cheques Por Fornecedor"
                          If Not F_Password(IDUsuario, "Opcoes_55") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAPagar"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                 
                 
                 
                  Case "Pedidos"
                          If Not F_Password(IDUsuario, "Opcoes_38") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAReceber"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                  Case "Pedidos Por Cliente"
                           If Not F_Password(IDUsuario, "Opcoes_39") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = True
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAReceber"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                    Case "Produtos Mais Vendidos"
                          If Not F_Password(IDUsuario, "Opcoes_40") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = False 'True
                           ListEscolher(0).Visible = False 'True
                           ListSelecionado(0).Visible = False 'True
                           LabelEscolher(0).Visible = False 'True
                           LabelSelecionado(0).Visible = False 'True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = False 'True
                           SSTabReport.TabVisible(0) = False 'True
                           ListSelecionado(0).Clear
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                           
                    Case "Produtos em Estoque Minimo"
                           If Not F_Password(IDUsuario, "Opcoes_41") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = False 'True
                           ListEscolher(0).Visible = False 'True
                           ListSelecionado(0).Visible = False 'True
                           LabelEscolher(0).Visible = False 'True
                           LabelSelecionado(0).Visible = False 'True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = False 'True
                           SSTabReport.TabVisible(0) = False 'True
                           ListSelecionado(0).Clear
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "Vendas"
                          If Not F_Password(IDUsuario, "Opcoes_58") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAReceber"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   
                   Case "Vendas Por Cliente"
                          If Not F_Password(IDUsuario, "Opcoes_60") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = True
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAReceber"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "Vendas Por Produto"
                          If Not F_Password(IDUsuario, "Opcoes_61") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                          
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "PDV_ProdutosRelatorios"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "Vendas Por Cliente - Analitico"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAReceber"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                   Case "Fechamento Financeiro"
                          If Not F_Password(IDUsuario, "Opcoes_36") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                   
                           Let FlagON = False 'True
                           ListEscolher(0).Visible = False 'True
                           ListSelecionado(0).Visible = False 'True
                           LabelEscolher(0).Visible = False 'True
                           LabelSelecionado(0).Visible = False 'True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = False 'True
                           SSTabReport.TabVisible(0) = False 'True
                           ListSelecionado(0).Clear
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                     Case "Fechamento Financeiro Diario"
                           Let FlagON = False 'True
                           ListEscolher(0).Visible = False 'True
                           ListSelecionado(0).Visible = False 'True
                           LabelEscolher(0).Visible = False 'True
                           LabelSelecionado(0).Visible = False 'True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = False 'True
                           SSTabReport.TabVisible(0) = False 'True
                           ListSelecionado(0).Clear
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                    Case "Lançamentos No Caixa"
                           If Not F_Password(IDUsuario, "Opcoes_37") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = False
                           ListEscolher(0).Visible = False
                           ListSelecionado(0).Visible = False
                           LabelEscolher(0).Visible = False
                           LabelSelecionado(0).Visible = False
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = False
                           SSTabReport.TabVisible(0) = False
                           ListSelecionado(0).Clear
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                    Case "Etiquetas de Codigo de Barra"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameQuantidade.Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           TxtQuantidade.Text = 1
                           FRecarregaList "PDV_ProdutosRelatorios"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                     Case "Estoque Atual"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameQuantidade.Visible = False
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "PDV_ProdutosRelatorios"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                     Case "Estoque Atual Valorizado"
                          
                           FRecarregaList "PDV_ProdutosRelatorios"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                     Case "Movimentações de Produtos"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameQuantidade.Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           TxtQuantidade.Text = 1
                           FRecarregaList "PDV_ProdutosRelatorios"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                     Case "Comissões de Vendedores"
                          If Not F_Password(IDUsuario, "Opcoes_81") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                          
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "Operador"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                     Case "Vendas com Crediario"
                          If Not F_Password(IDUsuario, "Opcoes_70") Then
                                S_ErroBox "Acesso Negado...", _
                                          "Verifique com o Administrador se tem acesso a esta tela ...", _
                                          "Verificação de Acesso..."
                                Exit Sub
                           End If
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           FRecarregaList "ContasAReceber"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                     Case "Clientes Sem Compras"
                          Clientes_SemMovimento.Show
                          
                     Case "Controle de Cheques"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = False
                           FRecarregaList "Clientes"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                    Case "Controle de Cheques por Cliente"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = False
                           FRecarregaList "ContasAReceber"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                    Case "Cheques a Receber"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = False
                           FRecarregaList "ContasAReceber"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                    Case "Cheques a Receber por Cliente"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = False
                           FRecarregaList "ContasAReceber"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                     Case "Cheques Depositados"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = False
                           FRecarregaList "Bancos"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                     Case "Cheques Recebidos"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = False
                           FRecarregaList "ContasAReceber"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                     Case "Cheques Recebidos por Cliente"
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = False
                           FRecarregaList "ContasAReceber"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                      Case "Gráfico Mensal de Vendas"
                           
                           Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameQuantidade.Visible = False
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           TxtQuantidade.Text = 1
                           FRecarregaList "PDV_ProdutosRelatorios"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"
                     Case "Gráfico Vendas por Hora"
                          Let FlagON = True
                           ListEscolher(0).Visible = True
                           ListSelecionado(0).Visible = True
                           LabelEscolher(0).Visible = True
                           LabelSelecionado(0).Visible = True
                           FrameQuantidade.Visible = False
                           FrameModeList.Visible = False
                           FrameOrderBy.Visible = False
                           txtBusca(0).Visible = True
                           SSTabReport.TabVisible(0) = True
                           TxtQuantidade.Text = 1
                           FRecarregaList "PDV_ProdutosRelatorios"
                           LabelTitulo.Caption = Node
                           mcroundbuttonReport(0).Caption = "Iniciar": SButtonIcon "Iniciar"

                    Case Else
                           Let FlagON = False
                           LabelTitulo.Caption = vbNullString
          End Select

          
          If FlagON Then
             ListEscolher(0).Visible = True
             ListSelecionado(0).Visible = True
             LabelEscolher(0).Visible = True
             LabelSelecionado(0).Visible = True
             txtBusca(0).Visible = True
             SSTabReport.TabVisible(0) = True
          End If
          
          SSTabReport.Tab = 0
          mcroundbuttonReport(0).Enabled = True
          nodx.EnsureVisible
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
        
        Dim CountForSSTab As Integer
        Dim TabelaE As String
        Dim CountForArray As Integer
        Dim CountFor As Integer
        Dim CountSSTab As Integer
        Dim TablesDB As New ADOX.Table
        Dim ColumnFields As New ADOX.Column
        Dim FlagPrimeiraCarga As Boolean


        For CountForArray = 0 To UBound(pToReportOption)
            If Trim(pToReportOption(CountForArray, 0)) <> vbNullString Then
                rstReport.Open "Pesquisa_" & Arquivo, CnnConexao, adOpenKeyset, adLockReadOnly
                SLoadListCustomers CountForArray
                SSTabReport.TabCaption(CountForArray) = pToReportOption(CountForArray, 0)
                SSTabReport.TabVisible(CountForArray) = True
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


Private Sub txtSaldoInicial_GotFocus()
        With TxtSaldoInicial
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtSaldoInicial_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If TxtSaldoInicial.Text = vbNullString Then TxtSaldoInicial.Text = "0,00"
           actDateBegin.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtSaldoInicial_LostFocus()
        'If CDbl(TxtSaldoInicial.Text) > 0 Then
            TxtSaldoInicial.Text = Format(TxtSaldoInicial.Text, cMaskCurrency)
        'End If
        TxtSaldoInicial.BackColor = IniColorLostFocus
End Sub



