VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form VendasOrcamentosFuros 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Orçamentos de Furos"
   ClientHeight    =   8595
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   16080
   Icon            =   "Vendas_OrcamentosFuros.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8595
   ScaleWidth      =   16080
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameGerarFatura 
      Height          =   7935
      Left            =   0
      TabIndex        =   73
      Top             =   8760
      Visible         =   0   'False
      Width           =   15975
      Begin VB.TextBox txtCondicoesPagamento 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   5640
         MaxLength       =   20
         TabIndex        =   75
         ToolTipText     =   "Condições de Pagamento"
         Top             =   1200
         Width           =   3255
      End
      Begin rdActiveDate.ActiveDate actData 
         Height          =   315
         Left            =   5040
         TabIndex        =   74
         Top             =   3120
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   1095
         Index           =   14
         Left            =   8640
         TabIndex        =   76
         ToolTipText     =   "Sair da Fatura"
         Top             =   4560
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1931
         Caption         =   "Sair"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosFuros.frx":0C9A
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   13
         Left            =   4680
         TabIndex        =   77
         ToolTipText     =   "Confirma Fatura"
         Top             =   4560
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "Confirma Fatura"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosFuros.frx":0E8C
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPagamento 
         Height          =   1575
         Left            =   5040
         TabIndex        =   78
         ToolTipText     =   "Grade de Vencimentos. Clique duas vezes para alterar a data de Vencimento"
         Top             =   2400
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   2778
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   12582912
         BackColorSel    =   16777215
         FocusRect       =   2
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin SimpleCombo.Combo ComboSubGrupo 
         Height          =   315
         Left            =   5640
         TabIndex        =   79
         ToolTipText     =   "SubGrupo Financeiro"
         Top             =   1560
         Width           =   3255
         _ExtentX        =   5741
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
      Begin SimpleCombo.Combo comboCliente 
         Height          =   315
         Left            =   5640
         TabIndex        =   80
         ToolTipText     =   "SubGrupo Financeiro"
         Top             =   840
         Width           =   6255
         _ExtentX        =   11033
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
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Gerar Fatura"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   360
         Index           =   0
         Left            =   4080
         TabIndex        =   87
         Top             =   240
         Width           =   6045
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Sub-Grupo Financeiro:"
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
         Index           =   7
         Left            =   3345
         TabIndex        =   86
         Top             =   1560
         Width           =   2220
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Condições de Pagamento:"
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
         Index           =   25
         Left            =   2985
         TabIndex        =   85
         Top             =   1200
         Width           =   2580
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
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
         Index           =   24
         Left            =   4800
         TabIndex        =   84
         Top             =   840
         Width           =   765
      End
      Begin VB.Label labOrcamento 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Este Orçamento já possui Fatura.  "
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   600
         Index           =   1
         Left            =   4320
         TabIndex        =   83
         Top             =   5760
         Width           =   6885
      End
      Begin VB.Label labOrcamento 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Ao gerar novamente a fatura anterior será deletada do Financeiro  "
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   360
         Index           =   2
         Left            =   2400
         TabIndex        =   82
         Top             =   6240
         Width           =   10965
      End
      Begin VB.Label labOrcamento 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "e um novo lançamento será feito no financeiro."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   960
         Index           =   3
         Left            =   3360
         TabIndex        =   81
         Top             =   6720
         Width           =   8205
      End
      Begin VB.Image Image1 
         Height          =   480
         Index           =   0
         Left            =   2400
         Picture         =   "Vendas_OrcamentosFuros.frx":106B
         Top             =   5640
         Width           =   480
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6735
      Left            =   14520
      ScaleHeight     =   6735
      ScaleWidth      =   1455
      TabIndex        =   35
      Top             =   120
      Width           =   1455
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   840
         TabIndex        =   36
         ToolTipText     =   "Ir para o próximo registro."
         Top             =   600
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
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
         Picture         =   "Vendas_OrcamentosFuros.frx":1375
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   840
         TabIndex        =   37
         ToolTipText     =   "Ir para a último registro"
         Top             =   120
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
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
         Picture         =   "Vendas_OrcamentosFuros.frx":154D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   38
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Relatorio"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosFuros.frx":1756
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   39
         ToolTipText     =   "Pesquisa  Orçamento de Equipamentos"
         Top             =   1920
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Pesquisa"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosFuros.frx":1953
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   40
         ToolTipText     =   "Excluir o  Orçamento de Furos"
         Top             =   2640
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Excluir     "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosFuros.frx":1B5C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   41
         ToolTipText     =   "Gravar ou Alterar um  Orçamento de Furos"
         Top             =   3360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Salvar     "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosFuros.frx":1D43
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   42
         ToolTipText     =   "Novo Orçamento de Furos"
         Top             =   4080
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Novo       "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosFuros.frx":1ECE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   43
         ToolTipText     =   "Sair do Orçamento de Furos"
         Top             =   4920
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Sair        "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosFuros.frx":20B3
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   44
         ToolTipText     =   "Ir para o primeiro registro"
         Top             =   120
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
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
         Picture         =   "Vendas_OrcamentosFuros.frx":22AA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   45
         ToolTipText     =   "Voltar para o registro anterior."
         Top             =   600
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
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
         Picture         =   "Vendas_OrcamentosFuros.frx":24B6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   10
         Left            =   0
         TabIndex        =   46
         ToolTipText     =   "Enviar  Ordem de Serviço. via e-mail."
         Top             =   5760
         Visible         =   0   'False
         Width           =   1335
         _ExtentX        =   2355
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
         Picture         =   "Vendas_OrcamentosFuros.frx":2690
         BackColor       =   14215660
      End
   End
   Begin VB.TextBox txtIDCliente 
      BackColor       =   &H000000C0&
      DataField       =   "Cnpj"
      DataSource      =   "datCliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   2040
      MaxLength       =   20
      TabIndex        =   34
      Top             =   7800
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox vrtIDOrcamento 
      BackColor       =   &H000000C0&
      DataField       =   "Cnpj"
      DataSource      =   "datCliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   120
      MaxLength       =   20
      TabIndex        =   33
      Top             =   7800
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtAutomatico 
      BackColor       =   &H000000C0&
      DataField       =   "Cnpj"
      DataSource      =   "datCliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   1080
      MaxLength       =   20
      TabIndex        =   32
      Top             =   7800
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   7935
      Left            =   12120
      TabIndex        =   23
      Top             =   0
      Width           =   2295
      Begin VB.TextBox vrtElaborado 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   24
         ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
         Top             =   2160
         Width           =   2055
      End
      Begin VB.Label LabelHorarioAdicional 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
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
         Height          =   375
         Left            =   0
         TabIndex        =   97
         Top             =   5760
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Horário Adicional:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   14
         Left            =   120
         TabIndex        =   96
         Top             =   5400
         Width           =   1650
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Taxa de Mobilização:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   22
         Left            =   120
         TabIndex        =   66
         Top             =   4560
         Width           =   1965
      End
      Begin VB.Label LabelTaxaMobilizacao 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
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
         Height          =   375
         Left            =   0
         TabIndex        =   65
         Top             =   4920
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Taxa de Estadia:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   21
         Left            =   120
         TabIndex        =   64
         Top             =   3840
         Width           =   1590
      End
      Begin VB.Label LabelTaxaEstadia 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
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
         Height          =   375
         Left            =   0
         TabIndex        =   63
         Top             =   4200
         Width           =   2010
      End
      Begin VB.Label LabelDesconto 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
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
         Height          =   375
         Left            =   0
         TabIndex        =   56
         Top             =   6480
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Desconto:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   15
         Left            =   120
         TabIndex        =   55
         Top             =   6120
         Width           =   960
      End
      Begin VB.Label LabelSubTotal 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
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
         Height          =   375
         Left            =   0
         TabIndex        =   54
         Top             =   3360
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SubTotal:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   12
         Left            =   120
         TabIndex        =   53
         Top             =   3120
         Width           =   900
      End
      Begin VB.Label LabelTotalOrcamento 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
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
         Height          =   375
         Left            =   120
         TabIndex        =   31
         Top             =   7080
         Width           =   1890
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Orçamento:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   10
         Left            =   120
         TabIndex        =   30
         Top             =   6840
         Width           =   1635
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Data Atual"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   29
         ToolTipText     =   "Data atual do orçamento."
         Top             =   1440
         Width           =   2070
      End
      Begin VB.Label LabelCodigo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   240
         TabIndex        =   28
         ToolTipText     =   "Número do Orçamento."
         Top             =   480
         Width           =   2055
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Orçamento de Furos Nº:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   1
         Left            =   120
         TabIndex        =   27
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Elaborado:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   13
         Left            =   600
         TabIndex        =   26
         Top             =   1920
         Width           =   1185
      End
      Begin VB.Line Line2 
         BorderWidth     =   2
         X1              =   0
         X2              =   2280
         Y1              =   2640
         Y2              =   2640
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Data"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   11
         Left            =   240
         TabIndex        =   25
         Top             =   1080
         Width           =   2055
      End
   End
   Begin VB.Frame FrameOrcamento 
      Height          =   7935
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12135
      Begin VB.TextBox txtContrato 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1800
         MaxLength       =   20
         TabIndex        =   90
         ToolTipText     =   "Numero do Contrato"
         Top             =   3480
         Width           =   1575
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   3360
         Picture         =   "Vendas_OrcamentosFuros.frx":2F6A
         Style           =   1  'Graphical
         TabIndex        =   89
         ToolTipText     =   "Gerar numero do contrato"
         Top             =   3480
         Width           =   375
      End
      Begin VB.Frame Frame3 
         ForeColor       =   &H00404040&
         Height          =   855
         Left            =   9000
         TabIndex        =   69
         Top             =   120
         Width           =   3015
         Begin VB.TextBox txtFatura 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   71
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
            Top             =   360
            Width           =   975
         End
         Begin VB.TextBox txtDataFatura 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1800
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   70
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Fatura"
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
            Index           =   28
            Left            =   120
            TabIndex        =   98
            Top             =   120
            Width           =   570
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data"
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
            Index           =   23
            Left            =   1800
            TabIndex        =   72
            Top             =   120
            Width           =   435
         End
      End
      Begin VB.TextBox txtReferencia 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6600
         MaxLength       =   50
         TabIndex        =   61
         Tag             =   "C"
         Top             =   2400
         Width           =   1935
      End
      Begin VB.TextBox txtHorarioAdicional 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   60
         Tag             =   "C"
         Top             =   3120
         Width           =   1935
      End
      Begin VB.TextBox txtValorDesconto 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6600
         MaxLength       =   50
         TabIndex        =   57
         Tag             =   "C"
         Top             =   3120
         Width           =   1935
      End
      Begin VB.TextBox txtTaxaEstadia 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   52
         Tag             =   "C"
         Top             =   2760
         Width           =   1935
      End
      Begin VB.TextBox txtTaxaMobilizacao 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6600
         MaxLength       =   50
         TabIndex        =   49
         Tag             =   "C"
         Top             =   2760
         Width           =   1935
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   8520
         Picture         =   "Vendas_OrcamentosFuros.frx":533C
         Style           =   1  'Graphical
         TabIndex        =   48
         Top             =   1680
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   8520
         Picture         =   "Vendas_OrcamentosFuros.frx":7036
         Style           =   1  'Graphical
         TabIndex        =   47
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox txtBairro 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   9
         Tag             =   "C"
         Top             =   960
         Width           =   2775
      End
      Begin VB.TextBox txtEndereco 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   8
         Tag             =   "C"
         Top             =   600
         Width           =   6735
      End
      Begin VB.TextBox txtCidade 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   5880
         MaxLength       =   50
         TabIndex        =   7
         Tag             =   "C"
         Top             =   960
         Width           =   2655
      End
      Begin VB.TextBox txtObservação 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1800
         MaxLength       =   255
         TabIndex        =   6
         ToolTipText     =   "Observação"
         Top             =   3840
         Width           =   6735
      End
      Begin VB.TextBox txtFaturamento 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1800
         MaxLength       =   80
         TabIndex        =   5
         ToolTipText     =   "Observação"
         Top             =   2400
         Width           =   1935
      End
      Begin VB.TextBox txtCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   4
         Tag             =   "C"
         Top             =   240
         Width           =   6735
      End
      Begin VB.TextBox txtObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1800
         MaxLength       =   100
         TabIndex        =   3
         Tag             =   "C"
         Top             =   1680
         Width           =   6735
      End
      Begin VB.TextBox TxtContato 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   2
         Tag             =   "C"
         Top             =   1320
         Width           =   2775
      End
      Begin VB.TextBox txtFone 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   5880
         MaxLength       =   50
         TabIndex        =   1
         Tag             =   "C"
         Top             =   1320
         Width           =   2655
      End
      Begin SimpleCombo.Combo ComboVendedor 
         Height          =   315
         Left            =   1800
         TabIndex        =   10
         Top             =   2040
         Width           =   6735
         _ExtentX        =   11880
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridOrcamento 
         Height          =   2415
         Left            =   120
         TabIndex        =   11
         ToolTipText     =   "Grade de Furos. Clique duas vezes para excluir um furo."
         Top             =   4560
         Width           =   11745
         _ExtentX        =   20717
         _ExtentY        =   4260
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   12582912
         BackColorSel    =   16777215
         FocusRect       =   2
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   11
         Left            =   120
         TabIndex        =   67
         ToolTipText     =   "Imprime a Fatura"
         Top             =   7080
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1296
         Caption         =   "Gerar Fatura"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosFuros.frx":8D30
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   12
         Left            =   2520
         TabIndex        =   68
         ToolTipText     =   "Consulta a Fatura"
         Top             =   7080
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1296
         Caption         =   "Consultar Fatura"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosFuros.frx":8F1D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   15
         Left            =   4680
         TabIndex        =   88
         ToolTipText     =   "Imprime Contrato"
         Top             =   7080
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1296
         Caption         =   "Contrato"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosFuros.frx":914E
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin rdActiveDate.ActiveDate actDataInicioContrato 
         Height          =   315
         Left            =   6630
         TabIndex        =   92
         ToolTipText     =   "Data de Inicio do Contrato"
         Top             =   3480
         Width           =   1905
         _ExtentX        =   3360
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
      Begin rdActiveDate.ActiveDate actDataFinalContrato 
         Height          =   315
         Left            =   10065
         TabIndex        =   94
         ToolTipText     =   "Data de Inicio do Contrato"
         Top             =   3480
         Width           =   1905
         _ExtentX        =   3360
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
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Data Final:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   1
         Left            =   9000
         TabIndex        =   95
         Top             =   3480
         Width           =   1020
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Data de Inicio:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   10
         Left            =   5085
         TabIndex        =   93
         Top             =   3480
         Width           =   1380
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contrato:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   26
         Left            =   780
         TabIndex        =   91
         Top             =   3480
         Width           =   915
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Referencia:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   20
         Left            =   5400
         TabIndex        =   62
         Top             =   2400
         Width           =   1065
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Horario Adicional:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   19
         Left            =   45
         TabIndex        =   59
         Top             =   3120
         Width           =   1650
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Desconto:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   16
         Left            =   5505
         TabIndex        =   58
         Top             =   3120
         Width           =   960
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Taxa de Estadia:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   6
         Left            =   105
         TabIndex        =   51
         Top             =   2760
         Width           =   1590
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Taxa de Mobilização:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   5
         Left            =   4500
         TabIndex        =   50
         Top             =   2760
         Width           =   1965
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   2
         Left            =   960
         TabIndex        =   22
         Top             =   240
         Width           =   735
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Obra:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   3
         Left            =   1155
         TabIndex        =   21
         Top             =   1680
         Width           =   540
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Vendedor:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   15
         Left            =   705
         TabIndex        =   20
         Top             =   2040
         Width           =   990
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Endereço:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   0
         Left            =   735
         TabIndex        =   19
         Top             =   600
         Width           =   960
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Bairro:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   4
         Left            =   1065
         TabIndex        =   18
         Top             =   960
         Width           =   630
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cidade:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   18
         Left            =   5040
         TabIndex        =   17
         Top             =   960
         Width           =   735
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Obs.:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   17
         Left            =   1185
         TabIndex        =   16
         Top             =   3840
         Width           =   510
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Faturamento:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   27
         Left            =   405
         TabIndex        =   15
         Top             =   2400
         Width           =   1290
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Furos"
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
         Height          =   435
         Index           =   0
         Left            =   -120
         TabIndex        =   14
         Top             =   4200
         Width           =   11400
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contato:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   7
         Left            =   855
         TabIndex        =   13
         Top             =   1320
         Width           =   840
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fone:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   9
         Left            =   5235
         TabIndex        =   12
         Top             =   1320
         Width           =   540
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   14040
      TabIndex        =   99
      Top             =   8040
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   873
      Caption         =   "Reg.:"
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Vendas_OrcamentosFuros.frx":9357
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Index           =   1
      Left            =   120
      Picture         =   "Vendas_OrcamentosFuros.frx":9540
      Top             =   8160
      Width           =   5700
   End
End
Attribute VB_Name = "VendasOrcamentosFuros"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rstOrcamentoFuros As New ADODB.Recordset
Dim rstOrcamentoFurosItens As New ADODB.Recordset
Dim sqlOrcamento As String
Dim sqlOrcamentoEquipamento As String
Dim sqlOrcamentoAcessorio As String
Dim IDOrcamento As Long
Dim FlagEquipamentoValor As Boolean
Dim FlagAcessorio As Boolean
Dim CountLine As Long
Dim axUltimaFatura As Long
Dim GerouFatura As Boolean
Dim aDiaFatura() As Integer
Dim WhereIm As Boolean
Private Sub SGerarContrato()
          Dim WhatReport As String

          S_Message "Verificando existencia da estrutura do relatório"
                    WhatReport = IniPathStructureReport & "rptContratoFuros.rpt"
                    If Dir(WhatReport) = vbNullString Then
                       S_ErroBox "Não foi localizado o arquivo de Estrutura do relatório no caminho: " & IniPathStructureReport, _
                                 "Vá a configuração do seu sistema na Aba Caminhos, informe quem que pasta estão os relatórios.", _
                                 "Validação de relatório"
                       S_EndOFMessage
                       Exit Sub
                    End If

          S_Message "Existe pedido ativo"
                    If Len(Trim(txtContrato.Text)) = 0 Then
                        S_ErroBox "Não foi informado o contrato para este Orçamento.", _
                                  "Informe o numero do contrato para imprimir o contrato.", _
                                  "Validação do Contrato."
                        Exit Sub
                    End If
                    If Val(txtIDCliente.Text) = 0 Then
                        S_ErroBox "Para gerar o contrato o cliente informado precisa estar cadastrado", _
                                  "Pesquise o cliente para informar no Orçamento.", _
                                  "Validação do Contrato."
                        Exit Sub
                    End If

          S_Message "Procura o  Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(WhatReport)
                    
                    S_ImpPreview

          S_Message "Carregando View do Relatório..."
                
                    pCrystalReport.RecordSelectionFormula = "{Eventos_OrcamentosFuros.FlagExclusao}=False " & _
                                                            " and {Eventos_OrcamentosFuros.ID_OrcamentoFuros} = " & vrtIDOrcamento.Text
                    pCrystalReport.FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", "'False'")
                    
          S_Message "Localizando base de dados para relatório..."
                    For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next

           ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
           ToolsIimpression.CRViewerRelatorios.ViewReport
           Set pCrystalReport = Nothing
           Set pCrystalDatabase = Nothing
           Set pCrystalDatabaseTables = Nothing
           Set pCrystalSubReport = Nothing
End Sub
Private Sub SGerarFatura()

        On Error GoTo errorGerarFatura
         
        Dim CountGrid As Integer
        Dim CountDetalhes As Integer
        Dim IncluirFatura As String
        
        If MSHFlexGridPagamento.Rows - 1 = 1 Then
              S_ErroBox "Não foram geradas as parcelas da Fatura. Informe as condições de pagamento", _
                        "Gerar as parcelas", _
                        "Validação de Campo..."
            Exit Sub
        End If
        
        If vrtIDOrcamento.Text = "" Then
            S_ErroBox "Para gerar Fatura, o Pedido precisa ser gravado antes", _
                      "Pedido não gravado.", _
                      "Validação de Campo..."
           Exit Sub
        End If
        
        'If Len(Trim(txtFatura.Text)) > 0 Then
        '    S_ErroBox "Este contrato já gerou fatura. Não pode gerar mais de uma fatura.", _
        '              "Fatura Gerada.", _
        '              "Validação de Campo..."
        '    Exit Sub
        'End If
        
        CnnConexao.BeginTrans
        
        'Pega ultima Fatura
        If Len(Trim(txtFatura.Text)) = 0 Then
             Dim rstUltimaFatura As New ADODB.Recordset
             Dim cmdUltimaFatura As New ADODB.Command
             
             'Set cmdUltimaFatura.ActiveConnection = CnnConexao
             '    cmdUltimaFatura.CommandText = "SP_ReturnVendasUltimaFatura"
             'Set rstUltimaFatura = cmdUltimaFatura.Execute(, EmpresaID, adCmdStoredProc)
             Let SqlView = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                   "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"

        
             Set rstUltimaFatura = CreateObject("ADODB.RecordSet")
             Set rstUltimaFatura.ActiveConnection = CnnConexao
             rstUltimaFatura.Open SqlView, , adOpenKeyset, adCmdTable
             
             With rstUltimaFatura
                   If .RecordCount > 0 Then
                      .MoveLast: .MoveFirst
                      
                      axUltimaFatura = Val(!UltimaFatura) + 1
                      axUltimaFatura = F_Zero(Str(axUltimaFatura), 6)
                                             
                     !UltimaFatura = axUltimaFatura
                     .Update
                     .Requery
                    
                      CnnConexao.Execute "Update Eventos_OrcamentosFuros Set " & _
                                         "NumeroFatura = '" & IIf(IsNull(axUltimaFatura), vbNullString, axUltimaFatura) & "', " & _
                                         "DataFatura = '" & Date & "'" & _
                                         "Where ID_OrcamentoFuros = " & vrtIDOrcamento.Text


                      Let sqlOrcamento = "Select * From Eventos_OrcamentosFuros " & _
                                         "Where (((Eventos_OrcamentosFuros.FlagExclusao)=False) and ((Eventos_OrcamentosFuros.ID_Empresa)=" & EmpresaID & "))"
                                         
                      Set rstOrcamentoFuros = CreateObject("ADODB.RecordSet")
                      Set rstOrcamentoFuros.ActiveConnection = CnnConexao
                      rstOrcamentoFuros.Open sqlOrcamento, , adOpenKeyset, adCmdTable
                      
                   End If
             End With
             txtFatura.Text = axUltimaFatura
             txtDataFatura.Text = Date
        End If
        GerouFatura = True
        
        'carregar os equipamentos e acessorios num só arquivo
        CnnConexao.Execute "Delete * from Temp_Relatorio"
       
        'Atualiza o Cliente em Orcamento de Manutenção
        CnnConexao.Execute "Update Eventos_OrcamentosFuros set ID_Cliente =  " & ComboCliente.id & _
                            " Where ID_OrcamentoFuros = " & vrtIDOrcamento.Text
         
        'grava os dados da Fatura
        CnnConexao.Execute "Delete * from Eventos_OrcamentosFurosFaturas " & _
                          "Where ID_OrcamentoFuros = " & vrtIDOrcamento.Text
                          
        For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
               If MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) <> vbNullString Then
                  Let SqlView = "Insert Into Eventos_OrcamentosFurosFaturas (ID_Empresa, ID_OrcamentoFuros, DataVencimento, Valor, DataCadastro) " & _
                                    "Values " & _
                                    "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) & "', " & Replace(Replace(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0), ".", ""), ",", ".") & ",'" & Date & "')"
                  CnnConexao.Execute (SqlView)
               End If
        Next

        'Insere no Financeiro
        SIntegrandoAoFinanceiro
        
        CnnConexao.CommitTrans
        
        S_Message "Ativando Impressão de Fatura..."
       
       If rstOrcamentoFuros.RecordCount > 0 Then rstOrcamentoFuros.MoveFirst
       rstOrcamentoFuros.Find "ID_OrcamentoFuros = " & vrtIDOrcamento.Text
       If Not rstOrcamentoFuros.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaFuros.rpt")

                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next

                        pCrystalReport.RecordSelectionFormula = "{Eventos_OrcamentosFuros.FlagExclusao}=False " & _
                                                                " and {Eventos_OrcamentosFuros.ID_OrcamentoFuros} = " & vrtIDOrcamento.Text & _
                                                                " and {Eventos_OrcamentosFurosItens.ID_OrcamentoFuros} = " & vrtIDOrcamento.Text
                                                               
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing
      Else
              S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      S_EndOFMessage
      Exit Sub
      
errorGerarFatura:
        CnnConexao.RollbackTrans
        S_ErroBox "Problemas ao gerar a Fatura. ", _
                  "Há dados inconsistentes para gerar a fatura. Favor verificar se não dados em branco", _
                  "Validação de Campo..."
End Sub

Private Sub SConsultarFatura()

        Dim CountGrid As Integer
       
        If Len(Trim(txtFatura.Text)) = 0 Then
            S_ErroBox "Não foi gerado fatura para este Orçamento. Gere a Fatura para depois consulta-la.", _
                      "Fatura Não Gerada.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        
   S_Message "Ativando Impressão de Fatura..."
       
       If rstOrcamentoFuros.RecordCount > 0 Then rstOrcamentoFuros.MoveFirst
       rstOrcamentoFuros.Find "ID_OrcamentoFuros = " & vrtIDOrcamento.Text
       If Not rstOrcamentoFuros.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaFuros.rpt")

                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next

                        pCrystalReport.RecordSelectionFormula = "{Eventos_OrcamentosFuros.FlagExclusao}=False " & _
                                                                " and {Eventos_OrcamentosFuros.ID_OrcamentoFuros} = " & vrtIDOrcamento.Text & _
                                                                " and {Eventos_OrcamentosFurosItens.ID_OrcamentoFuros} = " & vrtIDOrcamento.Text
                                                               
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing

      Else
              S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      S_EndOFMessage
End Sub
Private Sub SIntegrandoAoFinanceiro()

          'se este pedido gerou uma receita, será excluida e lançada novamente
            CnnConexao.Execute "Delete * from Financeiro_Financas Where ID_OrcamentoManutencao = " & vrtIDOrcamento.Text


            Rem *** INCLUIDO OS ITENS DO ORCAMENTO **************************
            S_Message "Gravando os detalhes da Requisicao"
                      Dim cmdInsetFinanceiro As New ADODB.Command
                      Dim parInsetFinanceiro As New ADODB.Parameter
                      Dim CountDetalhes As Integer
                      If MSHFlexGridPagamento.Rows = 1 Then
                          S_ErroBox "Não foi informado nenhum valor para ser carregado no financeiro", _
                                    "Informe uma Condição de Pagamento cadastrada", _
                                    "Consistência de Dados"
                          Exit Sub
                      End If
                      For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
                           With cmdInsetFinanceiro
                           Set .ActiveConnection = CnnConexao
                           .CommandText = "SPInsert_IntegracaoComFinanceiroManutencao"
                           .CommandType = adCmdStoredProc
                           If Trim(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
                              Set parInsetFinanceiro = .CreateParameter("parDataCadastro", adDate, , , Date): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDEstabelecimento", adInteger, , , ComboCliente.id): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDEmpresa", adInteger, , , EmpresaID): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDDocumento", adInteger, , , 9): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDocumento", adChar, , 50, txtFatura.Text): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parNotaFiscal", adChar, , 10, txtFatura.Text): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parTipo", adChar, , 5, "AD"): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDSubGrupo", adInteger, , , ComboSubGrupo.id): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parValor", adCurrency, , 12, CDbl(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0))): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDataPrevisao", adDate, , 10, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1)): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDataVencimento", adDate, , 10, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1)): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDataPagamento", adDate, , 10, Null): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDBanco", adInteger, , 10, 0): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parValorPago", adCurrency, , 12, 0): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parObjeto", adChar, , 50, "Furos "): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDPedido", adInteger, , 10, vrtIDOrcamento.Text): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parFlagOperacao", adBoolean, , 12, True): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parFlagStatus", adBoolean, , 12, False): .Parameters.Append parInsetFinanceiro
                              .Execute
                          End If
                          Set cmdInsetFinanceiro = Nothing
                          Set parInsetFinanceiro = Nothing
                          End With
                      Next
End Sub
Private Sub SGradeCondicoesPagamento()
        With MSHFlexGridPagamento
             .Clear: .Rows = 2: .Cols = 3: .Row = 0
             .Col = 0: .ColWidth(0) = 1500: .Text = "Valor": .ColAlignment(0) = flexAlignRightCenter
             .Col = 1: .ColWidth(1) = 1500: .Text = "Data": .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .ColWidth(2) = 1500: .Text = "Semana.": .ColAlignment(2) = flexAlignLeftCenter
             .Row = 1: .Col = 0
        End With
End Sub

Private Sub SDiasParaFaturar(argCondicao As String)
          Dim CountBarra As Integer
          Dim BarraContada As String
          Dim CountValido As Integer
          
          On Error GoTo errSDiasParaFaturar
          For CountBarra = 1 To Len(argCondicao)
               If Mid$(argCondicao, CountBarra, 1) = "/" Then
                  CountValido = CountValido + 1
                  ReDim Preserve aDiaFatura(CountValido)
                  aDiaFatura(CountValido) = CDbl(BarraContada)
                  Let BarraContada = vbNullString
               Else
                   BarraContada = BarraContada & Mid$(argCondicao, CountBarra, 1)
               End If
          Next
          
errSDiasParaFaturar:
                 S_EndOFMessage
End Sub
Private Sub SCondicaoDePagamento()
          Dim NovoValor As Currency
          Dim CountVezes As Integer
          Dim ADataE As Date
          
          If Len(Trim(txtCondicoesPagamento.Text)) = 0 Then txtCondicoesPagamento.Text = 0
          
          If Len(Trim(LabelOrcamento(8).Caption)) = 0 Then
                S_ErroBox "Não foi informada a Data de Inicio do Contrato.", _
                          "Informe a data de inicio do contrato.", _
                          "Consistencia de Dados..."
                Exit Sub
          End If
          
          SGradeCondicoesPagamento
          With MSHFlexGridPagamento
               .Row = 1
               If InStr(1, UCase(txtCondicoesPagamento.Text), "VISTA") > 0 Then
                  .TextMatrix(.Row, 0) = Format(LabelTotalOrcamento.Caption, cMaskCurrency)
                  .TextMatrix(.Row, 1) = Format(Date, cMaskDateFour)
                  .TextMatrix(.Row, 2) = F_Week(Format(Date, cMaskDateFour), IniToShowExtenseDate)
               Else
                  'Trazer os dias e quantidade
                  SDiasParaFaturar txtCondicoesPagamento.Text & "/"
                  Let NovoValor = Round(CDbl(LabelTotalOrcamento.Caption) / UBound(aDiaFatura), 2)
                  For CountVezes = 1 To UBound(aDiaFatura)
                      If CountVezes = 1 Then
                         If (NovoValor * UBound(aDiaFatura)) <> CDbl(LabelTotalOrcamento.Caption) Then
                            .TextMatrix(CountVezes, 0) = Format(NovoValor + CDbl(LabelTotalOrcamento.Caption) - (NovoValor * UBound(aDiaFatura)), cMaskCurrency)
                         Else
                            .TextMatrix(CountVezes, 0) = Format(NovoValor, cMaskCurrency)
                         End If
                      Else
                         .TextMatrix(CountVezes, 0) = Format(NovoValor, cMaskCurrency)
                      End If
                              
                      ' Validar a data pelo Feriado
                      ADataE = (CDate(Date) + (aDiaFatura(CountVezes) - 1))
                      Do While True
                               If Is_Holidays(CVDate(ADataE)) Then
                                  If IniHolidayAfter Then
                                     .Text = F_NewDate(ADataE, "+")
                                     Exit Do
                                  ElseIf IniHolidayBefore Then
                                         .Text = F_NewDate(ADataE, "-")
                                         Exit Do
                                  ElseIf IniHolidayToAccept Then
                                         Exit Do
                                  End If
                               ElseIf Is_EndOFWeek(ADataE) Then
                                      If IniHolidayAfter Then
                                         ADataE = F_NewDate(ADataE, "+")
                                      ElseIf IniHolidayBefore Then
                                             ADataE = F_NewDate(ADataE, "-")
                                      ElseIf IniHolidayToAccept Then
                                             Exit Do
                                      End If
                                Else
                                   Exit Do
                                End If
                        Loop
                        .TextMatrix(CountVezes, 1) = Format(ADataE, cMaskDateFour)
                        .TextMatrix(CountVezes, 2) = F_Week(ADataE, IniToShowExtenseDate)
                        .AddItem vbNullString
                  Next
                  S_FlexColor &HE0E0E0, &H80000005, MSHFlexGridPagamento
                         
                  .Row = 1: .Col = 1
                  .SetFocus
               End If
          End With
          
          S_EndOFMessage
End Sub

Private Sub SCombos()
                          
        S_Message "Carregando Vendedores"
                  Dim rstCombo As New ADODB.Recordset
                  Dim cmdCombo As New ADODB.Command
                  
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = "Pesquisa_Representante"
                  Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboVendedor.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombo = Nothing
                       Set cmdCombo = Nothing
                  End With
        
        S_Message "Carregando clientes"
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroCliente_Code", "SPVendas_ReturnCadastroCliente")
                  Set rstCombo = cmdCombo.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboCliente.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombo = Nothing
                       Set cmdCombo = Nothing
                  End With
                  
        S_Message "Carregando SubGrupo"
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = "SPReturn_TabelaSubGrupo"
                  Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboSubGrupo.DataArray = .GetRows(.RecordCount)
                          
                       End If
                       .Close
                       Set rstCombo = Nothing
                       Set cmdCombo = Nothing
                  End With
                  
        S_EndOFMessage
End Sub

Private Sub SPosicionamento()
         On Error Resume Next
        
          With rstOrcamentoFuros
               .Requery
                If .RecordCount > 0 Then
                    Select Case IniRegisterPositioning
                           Case Is = 0
                                If .RecordCount > 0 Then .MoveLast: .MoveFirst
                                SToLoad
                           Case Is = 1
                                If .RecordCount > 0 Then .MoveFirst: .MoveLast
                                SToLoad
                           Case Is = 2
                                SToNew
                    End Select
                Else
                    SToNew
                End If
         End With
End Sub

Private Sub SToSearchNumber()
          Dim Busca As String

          Let Busca = InputBox("Informe o número do Orçamento de Furos que deseja localizar.", "Busca pelo Número do Orçamento.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              
              With rstOrcamentoFuros
                     .MoveFirst
                     .Find "ID_OrcamentoFuros =" & Busca
                     If .EOF Then
                      
                         S_ErroBox "Nenhum Orçamento foi encontrado com o número Orçamento.", _
                                   "Refaça a busca ou chame relatórios e verique se existe o Orçamento que procura.", _
                                   "Busca sem sucesso..."
                         Exit Sub
                     Else
                        SToLoad
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                           "O que foi informado não é número de Orçamento.", _
                           "Busca cancelada..."
         End If

        S_EndOFMessage
End Sub


Private Sub actDataFinalContrato_GotFocus()
        With actDataFinalContrato
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub actDataFinalContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObservação.SetFocus
End Sub

Private Sub actDataFinalContrato_LostFocus()
         actDataFinalContrato.BackColor = IniColorLostFocus
End Sub

Private Sub actDataInicioContrato_GotFocus()
        With actDataInicioContrato
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub actDataInicioContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actDataFinalContrato.SetFocus
End Sub

Private Sub actDataInicioContrato_LostFocus()
        actDataInicioContrato.BackColor = IniColorLostFocus
End Sub


Private Sub ComboCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCondicoesPagamento.SetFocus
End Sub

Private Sub ComboSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(13).SetFocus
End Sub

Private Sub ComboVendedor_GotFocus()
        WhereIm = False
End Sub

Private Sub ComboVendedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtFaturamento.SetFocus
End Sub

Private Sub CommandButtonCadaster_Click(Index As Integer)
        Select Case Index
           Case 0
                   If txtContrato.Text <> vbNullString Then Exit Sub
           
                   Dim rstUltimoContrato As New ADODB.Recordset
                   Dim sqlUltimoContrato As String
                   
                   Let sqlUltimoContrato = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                         "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"

                   Set rstUltimoContrato = CreateObject("ADODB.RecordSet")
                   Set rstUltimoContrato.ActiveConnection = CnnConexao
                   rstUltimoContrato.Open sqlUltimoContrato, , adOpenKeyset, adCmdTable
             
                   With rstUltimoContrato
                        If .RecordCount > 0 Then
                           .MoveLast: .MoveFirst
                      
                           txtContrato.Text = Val(!UltimoContrato) + 1
                           txtContrato.Text = F_Zero(Str(txtContrato.Text), 5)
                           
                           !UltimoContrato = txtContrato.Text
                           .Update
                           .Requery
                           
                           actDataInicioContrato.SetFocus
                        End If
                   End With
          End Select
End Sub

Private Sub CommandButtonTable_Click(Index As Integer)
        Select Case Index
               Case 0
                        With ToolsSensitiveSearchCadastros
                               .PassVarWhoParameters = "Vendas_CadastroObras|ID_Obras/Fantasia/Nome|ID_Obras/Fantasia/Nome|1|2"
                               .PassVarWhoForm = Me.Name
                               .PassVarWhoField = "Obra"
                               .Show
                        End With
               Case 1
                        With ToolsSensitiveSearchCadastros
                                .PassVarWhoParameters = "Cadastro_Clientes|ID_Cliente/CNPJ/Fantasia/Nome|ID_Cliente/CNPJ/Apelido/Nome|1|2"
                                .PassVarWhoForm = Me.Name
                                .PassVarWhoField = "Cliente"
                                .PassVarWhoSql = "SP_ReturnClientes"
                                .Show
                         End With
        End Select
        S_EndOFMessage
End Sub

Private Sub LabelTotalOrcamento_Change()
        mcroundbuttonMenu(7).Enabled = CDbl(LabelTotalOrcamento.Caption) > 0
        mcroundbuttonMenu(6).Enabled = CDbl(LabelTotalOrcamento.Caption) > 0
End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 15: SGerarContrato
               Case 14: FrameGerarFatura.Visible = False: txtCliente.SetFocus
               Case 13
                        If MsgBox("Confirma Emissão da Fatura?", _
                               vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                               "Gerar Fatura...") = vbNo Then GoTo GoSToNaoGerar
                        SGerarFatura
               Case 12: SConsultarFatura
               Case 11
                             If Len(Trim(txtContrato)) = 0 Then
                                   S_ErroBox "Não foi informado o numero do Contrato.", _
                                             "Informe o Contrato antes de fazer a Fatura.", _
                                              "Exclusão cancelada..."
                                    Exit Sub
                             End If
                             
                             FrameGerarFatura.Visible = True: FrameGerarFatura.Top = 0: SGradeCondicoesPagamento
                             'If rstOrcamentoFuros!ID_Cliente > 0 Then
                             If txtFatura.Text <> vbNullString > 0 Then
                                   ComboCliente.id = txtIDCliente.Text
                                   labOrcamento(1).Visible = True
                                   labOrcamento(2).Visible = True
                                   labOrcamento(3).Visible = True
                             Else
                                   labOrcamento(1).Visible = False
                                   labOrcamento(2).Visible = False
                                   labOrcamento(3).Visible = False
              
                             End If
                             ComboCliente.SetFocus
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave
               Case 6: SToExclude
               Case 5: SToSearch
               Case 4: SToReport
               Case 3: SToLastRegister
               Case 2: SToNextRegister
               Case 1: SToPreviousRegister
               Case 0: SToFirstRegister
        End Select
        
GoSToNaoGerar:
       S_EndOFMessage
End Sub

Private Sub MSHFlexGridOrcamento_GotFocus()
        S_ToMarkActiveCell MSHFlexGridOrcamento.Col, MSHFlexGridOrcamento.Row, MSHFlexGridOrcamento
        WhereIm = True
End Sub

Private Sub MSHFlexGridOrcamento_KeyUp(KeyCode As Integer, Shift As Integer)
          If KeyCode = vbKeyDelete Then
            If MsgBox("Deseja Excluir esta Forma de Pagamento ?", _
                         vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                         "Pedido de Exclusão de Preços") = vbYes Then
               MSHFlexGridOrcamento.RemoveItem MSHFlexGridOrcamento.Row
            End If
         End If

End Sub


Private Sub SCalculoTotalNaGrade()
          Dim pContadorLoop As Currency

          LabelTotalOrcamento.Caption = "0,00"
          LabelSubTotal.Caption = 0
          With MSHFlexGridOrcamento
                For pContadorLoop = 1 To .Rows - 1
                    .TextMatrix(pContadorLoop, 8) = Format(IIf(Trim(.TextMatrix(pContadorLoop, 1)) = vbNullString, 0, .TextMatrix(pContadorLoop, 1)) _
                                                 * IIf(Trim(.TextMatrix(pContadorLoop, 7)) = vbNullString, 0, .TextMatrix(pContadorLoop, 7)), cMaskCurrency)
                    LabelSubTotal.Caption = Format(CDbl(LabelSubTotal.Caption) + CDbl(.TextMatrix(pContadorLoop, 8)), cMaskCurrency)
                     
                Next
          End With
          LabelTotalOrcamento.Caption = Format(CDbl(LabelSubTotal.Caption) + CDbl(txtTaxaEstadia.Text) + CDbl(txtTaxaMobilizacao.Text) + CDbl(txtHorarioAdicional.Text) - CDbl(txtValorDesconto.Text), cMaskCurrency)
          S_EndOFMessage
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        On Error GoTo errSLastLine

        Let CountLine = 0
        aGrade.SetFocus
        For CountLine = 1 To aGrade.Rows - 1
            SendKeys "{DOWN}", True
        Next

errSLastLine:
           S_EndOFMessage
End Sub

Private Function F_BuscaNasGrades(argCodigo As String, ColKey As Integer, argGrid As MSHFlexGrid)
        Dim ColunaAtual As Integer
        Dim pContadorLoop As Integer

        With argGrid
               If .Rows > 1 Then
                  .Col = ColKey
                  Let pContadorLoop = 0
                  For pContadorLoop = 1 To .Rows - 2
                       .Row = pContadorLoop
                       If F_Zero(.Text, 5) = F_Zero(argCodigo, 5) Then F_BuscaNasGrades = .Row: Exit Function
                  Next
                  F_BuscaNasGrades = 0
               End If

               Let .Row = .Rows - 1
        End With
End Function

Private Function FOrcamento(argString As String) As Boolean
          Dim Flag As Boolean

          Let Flag = True

          Select Case argString
                 Case "Cliente"
                      If Len(Trim(txtCliente.Text)) = 0 Then
                         S_ErroBox "O Cliente não foi informado.", _
                                   "É necessário informar um cliente para o Pedido.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                  Case "Obra"
                      If Len(Trim(txtObra.Text)) = 0 Then
                        S_ErroBox "Não foi informada nenhuma Obra...", _
                                  "É necessário informar uma Obra.", _
                                  "Validação de Campos"
                        Let Flag = False
                      End If
                
          End Select

          If Not Flag Then
             Select Case argString
                    Case "Cliente": txtCliente.SetFocus
                    Case "Obra": txtObra.SetFocus
            End Select
          End If

          FOrcamento = Flag
          S_EndOFMessage
End Function


Private Sub SToExclude()
        On Error GoTo errGoSToExclude

        If Trim(vrtIDOrcamento.Text) = vbNullString Then
           S_ErroBox "Não existe nenhum Orçamento de Furos carregado no momento.", _
                     "Carregue o Orçamento de Furos que deseja Excluir.", _
                     "Exclusão cancelada..."
           GoTo GoSToExclude
        End If

        If MsgBox("Deseja realmente Excluir este Orçamento de Furos?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

         S_Message "Excluindo registro..."
                   With rstOrcamentoFuros
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_OrcamentoFuros =" & vrtIDOrcamento.Text
                        If Not .EOF Then
                           !FlagExclusao = True
                           !LoginExclusao = pUsuarioLogado
                           !DataExclusao = Date
                           !HoraExclusao = time
                           .Update
                           .Requery

                           S_Message "Marcando para exclusao todos os itens"
                                  CnnConexao.Execute "Update Eventos_OrcamentosFurosItens " & _
                                                     "Set Eventos_OrcamentosFurosItens.FlagExclusao=False " & _
                                                     "Where Eventos_OrcamentosFurosItens.ID_OrcamentoFuros=" & vrtIDOrcamento.Text
                                                     
                                   MsgBox "Exclusão concluida com sucesso.", vbExclamation, "Exclusão!"
                                  
                                  SToLoad
                         End If
                    End With

GoSToExclude:
             S_EndOFMessage
             Exit Sub

errGoSToExclude:
   
    S_EndOFMessage
End Sub

Private Sub SToSearch()

        If WhereIm Then
                With ToolsSensitiveSearchCadastros
                       .PassVarWhoParameters = "Cadastro_Furos|ID_Furo/Codigo/Descricao|ID_Furo/Código/Descrição|1|2"
                       .PassVarWhoForm = Me.Name
                       .PassVarWhoField = "Furos"
                      .Show
                 
                 End With
        Else
                 With ToolsSensitiveSearchPedidos
                            .PassVarWhoForm = Me.Name
                            .Show
                 End With
        End If
        S_EndOFMessage
End Sub

Private Sub SToReport()
          Dim WhatReport As String

          S_Message "Verificando existencia da estrutura do relatório"
                    WhatReport = IniPathStructureReport & "rptOrcamentosFuros.rpt"
                    If Dir(WhatReport) = vbNullString Then
                       S_ErroBox "Não foi localizado o arquivo de Estrutura do relatório no caminho: " & IniPathStructureReport, _
                                 "Vá a configuração do seu sistema na Aba Caminhos, informe quem que pasta estão os relatórios.", _
                                 "Validação de relatório"
                       S_EndOFMessage
                       Exit Sub
                    End If

                    If Val(LabelCodigo.Caption) = 0 Then
                        S_ErroBox "Nenhum pedido foi escolhido para impressão.", _
                                  "Escolha um pedido para iniciar a impressão.", _
                                  "Validação para impressão."
                                   Exit Sub
                    End If

          S_Message "Procura o  Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(WhatReport)
                    
                    S_ImpPreview

          S_Message "Carregando View do Relatório..."
                
                    pCrystalReport.RecordSelectionFormula = "{Eventos_OrcamentosFuros.FlagExclusao}=False " & _
                                                            " and {Eventos_OrcamentosFuros.ID_OrcamentoFuros} = " & vrtIDOrcamento.Text
                                                          '  " and {Eventos_OrcamentosFurosAcessorios.ID_OrcamentoFuros} = " & vrtIDOrcamento.Text
                                                          '  " and {Eventos_OrcamentosFurosItens.ID_OrcamentoFuros} = " & vrtIDOrcamento.Text
                    pCrystalReport.FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", "'False'")
                    
          S_Message "Localizando base de dados para relatório..."
                    For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next

           ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
           ToolsIimpression.CRViewerRelatorios.ViewReport
           Set pCrystalReport = Nothing
           Set pCrystalDatabase = Nothing
           Set pCrystalDatabaseTables = Nothing
           Set pCrystalSubReport = Nothing


           S_EndOFMessage
End Sub

Private Sub SToLastRegister()
        If F_MoveRegister(rstOrcamentoFuros, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_MoveRegister(rstOrcamentoFuros, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
       If F_MoveRegister(rstOrcamentoFuros, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_MoveRegister(rstOrcamentoFuros, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToLoad()
         On Error GoTo errGoSToLoad

         SToNew

         Rem *** CARREGANDO CABEÇA DO ORÇAMENTO ***
         With rstOrcamentoFuros
                If .RecordCount = 0 Then GoTo GoSToLoad

                S_Message "Cabeça do Orcamento..."
                        LabelCodigo.Caption = F_Zero(CStr(!ID_OrcamentoFuros), 5)
                        vrtIDOrcamento.Text = !ID_OrcamentoFuros
                        IDOrcamento = !ID_OrcamentoFuros
                        If Not IsNull(!ID_Vendedor) Then ComboVendedor.id = !ID_Vendedor
                        If Not IsNull(!ID_Cliente) Then txtIDCliente.Text = !ID_Cliente
                        If Not IsNull(!Cliente) Then txtCliente.Text = !Cliente
                        If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                        If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                        If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                        If Not IsNull(!Obra) Then txtObra.Text = !Obra
                        If Not IsNull(!fone) Then txtFone.Text = !fone
                        If Not IsNull(!Contato) Then txtContato.Text = !Contato
                        If Not IsNull(!Faturamento) Then txtFaturamento.Text = !Faturamento
                        If Not IsNull(!Elaborado) Then vrtElaborado.Text = !Elaborado
                        If Not IsNull(!Contrato) Then txtContrato.Text = !Contrato
                        If Not IsNull(!DataInicioContrato) Then actDataInicioContrato.Text = !DataInicioContrato
                        If Not IsNull(!DataFinalContrato) Then actDataFinalContrato.Text = !DataFinalContrato
                        If Not IsNull(!Referencia) Then txtReferencia.Text = !Referencia
                        If Not IsNull(!TaxaEstadia) Then txtTaxaEstadia.Text = Format(!TaxaEstadia, cMaskCurrency)
                        If Not IsNull(!TaxaMobilizacao) Then txtTaxaMobilizacao.Text = Format(!TaxaMobilizacao, cMaskCurrency)
                        If Not IsNull(!ValorAcrescimo) Then txtHorarioAdicional.Text = Format(!ValorAcrescimo, cMaskCurrency)
                        If Not IsNull(!ValorDesconto) Then txtValorDesconto.Text = Format(!ValorDesconto, cMaskCurrency)
                        If Not IsNull(!TotalOrcamento) Then LabelTotalOrcamento.Caption = Format(!TotalOrcamento, cMaskCurrency)
                        If Not IsNull(!Observacao) Then txtObservação.Text = !Observacao
                        If Not IsNull(!NumeroFatura) Then txtFatura.Text = !NumeroFatura
                         If Not IsNull(!DataFatura) Then txtDataFatura.Text = !DataFatura
                        If Not IsNull(!DataCadastro) Then LabelOrcamento(8).Caption = !DataCadastro
                        
                        LabelHorarioAdicional.Caption = txtHorarioAdicional.Text
                        LabelTaxaEstadia.Caption = txtTaxaEstadia.Text
                        LabelTaxaMobilizacao.Caption = txtTaxaMobilizacao.Text
                        LabelDesconto.Caption = txtValorDesconto.Text
         End With

         Rem *** CARREGANDO ITENS DO ORCAMENTO ***
         Dim rstOrcamentoItens As New ADODB.Recordset
         Dim cmdOrcamentoItens As New ADODB.Command
         
         Set cmdOrcamentoItens.ActiveConnection = CnnConexao
             cmdOrcamentoItens.CommandText = "SP_ReturnOrcamentoFurosItens"
         Set rstOrcamentoItens = cmdOrcamentoItens.Execute(, vrtIDOrcamento.Text, adCmdStoredProc)
         With rstOrcamentoItens
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   
                   Do While Not .EOF
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 0) = IIf(IsNull(!ID_Furo), vbNullString, !ID_Furo)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 1) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 2) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 3) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 4) = IIf(IsNull(!Observacao), vbNullString, !Observacao)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 5) = IIf(IsNull(!Profundidade), vbNullString, !Profundidade)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 6) = Format(IIf(IsNull(!Preco), 0, !Preco), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 7) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 8) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                            .MoveNext
                            MSHFlexGridOrcamento.AddItem vbNullString
                   Loop
                End If
                .Close
                Set rstOrcamentoItens = Nothing
                Set cmdOrcamentoItens = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridOrcamento
        
         SCalculoTotalNaGrade
        
         txtCliente.SetFocus

GoSToLoad:
         S_EndOFMessage
         Exit Sub

errGoSToLoad:
   
    S_EndOFMessage
End Sub

Private Sub SToSave()
        On Error GoTo errGoSToSave
        
        Dim CountDetalhes As Integer
        Dim TotalReposicao As Double
        
        S_Message "Consistencia dos dados..."
                 If Not FOrcamento("Cliente") Then GoTo GoSToSave
                 If Not FOrcamento("Obra") Then GoTo GoSToSave

        S_Message "Gravando"
                  With rstOrcamentoFuros
                       If Trim(vrtIDOrcamento.Text) = vbNullString Then
                          .AddNew
                       Else
                          .Find "ID_OrcamentoFuros=" & vrtIDOrcamento.Text
                          If Not .EOF Then
                             If MsgBox("Orçamento de Furos já Cadastrado!" & vbCrLf & _
                                "Deseja realmente alterar?", _
                                vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                "Pedido de Alteração.") = vbNo Then GoTo GoSToSave
                             End If
                           End If

                           Rem *** GRAVANDO CABEÇA DO ORÇAMENTO ***
                           !ID_Empresa = EmpresaID
                           !ID_Cliente = IIf(IsNull(txtIDCliente.Text), vbNullString, txtIDCliente.Text)
                           !Cliente = IIf(IsNull(txtCliente.Text), vbNullString, txtCliente.Text)
                           !Endereco = IIf(IsNull(txtEndereco.Text), vbNullString, txtEndereco.Text)
                           !Bairro = IIf(IsNull(txtBairro.Text), vbNullString, txtBairro.Text)
                           !Cidade = IIf(IsNull(txtCidade.Text), vbNullString, txtCidade.Text)
                           !Obra = IIf(IsNull(txtObra.Text), vbNullString, txtObra.Text)
                           !Elaborado = pUsuarioLogado
                           !Contrato = IIf(IsNull(txtContrato.Text), vbNullString, txtContrato.Text)
                           If Len(Trim(actDataInicioContrato.Text)) > 0 Then !DataInicioContrato = actDataInicioContrato.Text
                           If Len(Trim(actDataFinalContrato.Text)) > 0 Then !DataFinalContrato = actDataFinalContrato.Text
                           !Faturamento = IIf(IsNull(txtFaturamento.Text), vbNullString, txtFaturamento.Text)
                           !fone = IIf(IsNull(txtFone.Text), vbNullString, txtFone.Text)
                           !Contato = IIf(IsNull(txtContato.Text), vbNullString, txtContato.Text)
                           !Referencia = IIf(IsNull(txtReferencia.Text), vbNullString, txtReferencia.Text)
                           !TaxaEstadia = CDbl(IIf(Trim(txtTaxaEstadia.Text) = vbNullString, "0", txtTaxaEstadia.Text))
                           !TaxaMobilizacao = CDbl(IIf(Trim(txtTaxaMobilizacao.Text) = vbNullString, "0", txtTaxaMobilizacao.Text))
                           !ValorAcrescimo = CDbl(IIf(IsNull(txtHorarioAdicional.Text), vbNullString, txtHorarioAdicional.Text))
                           !ValorDesconto = CDbl(IIf(Trim(txtValorDesconto.Text) = vbNullString, "0", txtValorDesconto.Text))
                           !TotalOrcamento = CDbl(IIf(Trim(LabelTotalOrcamento.Caption) = vbNullString, "0", LabelTotalOrcamento.Caption))
                           !Observacao = IIf(IsNull(txtObservação.Text), vbNullString, txtObservação.Text)
                           !ID_Vendedor = ComboVendedor.id
                          
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                           Let IDOrcamento = !ID_OrcamentoFuros
                           vrtIDOrcamento.Text = !ID_OrcamentoFuros
                       'End If
                     End With

                     Rem *** ITEM DO ORÇAMENTO **************************
                       S_Message "Marcando para exclusao todos os itens"
                                 CnnConexao.Execute "Delete * from Eventos_OrcamentosFurosItens " & _
                                                    "Where Eventos_OrcamentosFurosItens.ID_OrcamentoFuros=" & IDOrcamento

                       S_Message "Gravando os detalhes do Pedido"
                                With MSHFlexGridOrcamento
                                     For CountDetalhes = 1 To .Rows - 1
                                         If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                               rstOrcamentoFurosItens.AddNew
                                               rstOrcamentoFurosItens!ID_Empresa = EmpresaID
                                               rstOrcamentoFurosItens!ID_OrcamentoFuros = IDOrcamento
                                               rstOrcamentoFurosItens!ID_Furo = .TextMatrix(CountDetalhes, 0)
                                               rstOrcamentoFurosItens!quantidade = .TextMatrix(CountDetalhes, 1)
                                               rstOrcamentoFurosItens!Observacao = .TextMatrix(CountDetalhes, 4)
                                               rstOrcamentoFurosItens!Profundidade = .TextMatrix(CountDetalhes, 5)
                                               rstOrcamentoFurosItens!Preco = Replace(Replace(.TextMatrix(CountDetalhes, 6), ".", ""), ",", ".")
                                               rstOrcamentoFurosItens!ValorUnitario = Replace(Replace(.TextMatrix(CountDetalhes, 7), ".", ""), ",", ".")
                                               rstOrcamentoFurosItens!ValorTotal = Replace(Replace(.TextMatrix(CountDetalhes, 8), ".", ""), ",", ".")
                                               If IsNull(rstOrcamentoFurosItens!DataCadastro) Then rstOrcamentoFurosItens!DataCadastro = Date
                                               rstOrcamentoFurosItens.Update
                                            End If
                                        Next
                                 End With
                        Rem ***********************************************
                      
                         MsgBox "Orçamento Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                        'SToNew
                        'rstOrcamentoFuros.MoveLast
                        SToLoad
GoSToSave:

errGoSToSave:
    S_EndOFMessage
End Sub

Private Sub SToNew()
       
        On Error GoTo errGoSToNew

        Dim Controles As Control
        
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.id = 0
        Next
        GerouFatura = False
        txtIDCliente.Text = 0
        actDataInicioContrato.Text = vbNullString
        actDataFinalContrato.Text = vbNullString
        txtHorarioAdicional.Text = "0,00"
        txtTaxaEstadia.Text = "0,00"
        txtTaxaMobilizacao.Text = "0,00"
        txtHorarioAdicional.Text = "0,00"
        txtValorDesconto.Text = "0,00"
        LabelOrcamento(8).Caption = Date
        LabelCodigo.Caption = "00000"
        LabelSubTotal.Caption = "00"
        LabelDesconto.Caption = "00"
        LabelTotalOrcamento.Caption = "0,00"

        SGradeTitulo
        txtCliente.SetFocus
errGoSToNew:
    S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub MSHFlexGridOrcamento_Click()
          With MSHFlexGridOrcamento
                 If .Col = 2 Then
                    ' SCallMeMSHFlexGrid 0
                 Else
                     S_ToMarkActiveCell MSHFlexGridOrcamento.Col, MSHFlexGridOrcamento.Row, MSHFlexGridOrcamento
                     'SCorPelaRequisicaoItens
                 End If
          End With
End Sub

Private Sub MSHFlexGridOrcamento_DblClick()
        Dim xExcluir As String

        With MSHFlexGridOrcamento
             .Col = 0
             Let xExcluir = .Text

             .Col = 2
             Let xExcluir = xExcluir & " - " & .Text
             If Len(Trim(.Text)) = 0 Then
                MsgBox "Não há informações nesta linha. Escolha uma linha com dados para exluir.", vbCritical, "Verificação de Dados"
                Exit Sub
             End If
             

             If MsgBox(xExcluir & vbCrLf & vbCrLf & "Deseja Realmente excluir este Furo da Grade?" & vbCrLf & vbCrLf & "Atenção: Este equipamento ficará livre para Locação.", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridOrcamento

             S_Message "Excluido da grade..."
             .RemoveItem .Row
             .AddItem vbNullString
                    
             SCalculoTotalNaGrade
        End With

GoMSHFlexGridOrcamento:
         S_EndOFMessage
End Sub

Private Sub MSHFlexGridOrcamento_KeyPress(KeyAscii As Integer)
       
          On Error GoTo errMshfDetalhesKeyPress
      
          Dim Axcont As Integer
          Dim CelulaAnterior As Integer
          Dim EquipaAnt As String
          Dim EquipamentoLancado As Boolean
          Dim QuantidadeXValor As Currency
          Dim Cmd As New ADODB.Command

          With MSHFlexGridOrcamento
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 1 'Quantidade
                                         If Trim(.Text) = vbNullString Then .Text = 1
                                         .Col = 2
                                         S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 2 'Codigo
                                        S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                        If Trim(.Text) = vbNullString Then
                                           With MSHFlexGridOrcamento
                                                .Col = 2: .SetFocus
                                           End With
                                        Else
                                           Dim rstFuro As New ADODB.Recordset
                                           Dim cmdFuro As New ADODB.Command
                                           .Text = F_Zero(.Text, 3)
                                           
                                           Set cmdFuro.ActiveConnection = CnnConexao
                                               cmdFuro.CommandText = "SP_ReturnFurosOrcamento"
                                           Set rstFuro = cmdFuro.Execute(, .TextMatrix(.Row, .Col), adCmdStoredProc)
                                           If rstFuro.RecordCount > 0 Then
                                              .TextMatrix(.Row, 0) = rstFuro!ID_Furo
                                              .TextMatrix(.Row, 3) = IIf(IsNull(rstFuro!Descricao), vbNullString, rstFuro!Descricao)
                                              .TextMatrix(.Row, 6) = IIf(IsNull(rstFuro!Preco), vbNullString, Format(rstFuro!Preco, cMaskCurrency))
                                              .Col = 3
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           Else
                                              S_ErroBox "Furo não foi localizado", _
                                                        "Verifique se houve o cadastro deste Furo.", _
                                                        "Validação de Campo..."
                                              .Col = 1:  .SetFocus
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           End If
                                           Set rstFuro = Nothing
                                           Set cmdFuro = Nothing
                                        End If
                                        .Col = 4
                                        
                                    Case 3 'Descricao
                                           .Col = 4
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 4 'Observação
                                           .Col = 5
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 5 'Profundidade
                                           If Trim(.Text) = vbNullString Then .Text = 1
                                           .Col = 6
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 6 'Preco
                                            If Trim(.Text) = vbNullString Then .Text = 1
                                            .TextMatrix(.Row, 6) = Format(.TextMatrix(.Row, 6), cMaskCurrency)
                                            .TextMatrix(.Row, 7) = Format((IIf(Trim(.TextMatrix(.Row, 5)) = vbNullString, 0, .TextMatrix(.Row, 5)) _
                                                                    * IIf(Trim(.TextMatrix(.Row, 6)) = vbNullString, 0, .TextMatrix(.Row, 6))), cMaskCurrency)
                                             .TextMatrix(.Row, 8) = Format((IIf(Trim(.TextMatrix(.Row, 1)) = vbNullString, 0, .TextMatrix(.Row, 1)) _
                                                                    * IIf(Trim(.TextMatrix(.Row, 7)) = vbNullString, 0, .TextMatrix(.Row, 7))), cMaskCurrency)
                                            .Col = 7
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 7 'Valor Unitario
                                           If Trim(.Text) = vbNullString Then
                                              S_ErroBox "Não foi informado o valor do furo.", _
                                                        "Informe o valor do furo.", _
                                                        "Validações de Campos"
                                              .Col = 5: .SetFocus
                                           Else
                                              .TextMatrix(.Row, 7) = Format(.TextMatrix(.Row, 7), cMaskCurrency)
                                              .TextMatrix(.Row, 8) = Format((IIf(Trim(.TextMatrix(.Row, 1)) = vbNullString, 0, .TextMatrix(.Row, 1)) _
                                                                    * IIf(Trim(.TextMatrix(.Row, 7)) = vbNullString, 0, .TextMatrix(.Row, 7))), cMaskCurrency)
                                              .Col = 8
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           End If
                                    
                                    Case 8 'Total
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           .AddItem vbNullString
                                           If .Row + 1 = .Rows Then
                                              .Row = .Rows - 1
                                           Else
                                              .Row = .Row + 1
                                           End If
                                               
                                           SCalculoTotalNaGrade
                                           SLastLine MSHFlexGridOrcamento
                                           S_ToMarkActiveCell MSHFlexGridOrcamento.Col, MSHFlexGridOrcamento.Row, MSHFlexGridOrcamento
                                           .Col = 1: .SetFocus
                                   End Select
                           Case vbKeyBack
                                If .Col = 1 Or .Col = 2 Or .Col = 3 Or .Col = 4 Or .Col = 5 Or .Col = 6 Or .Col = 7 Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                   .Text = vbNullString
                                End If
                           Case 44
                                If .Col = 1 Or .Col = 2 Or .Col = 3 Or .Col = 4 Or .Col = 5 Or .Col = 6 Or .Col = 7 Then .Text = .Text + Chr(KeyAscii)
                           Case Else
                                If .Col = 1 Or .Col = 2 Or .Col = 4 Then
                                   .Text = .Text + Chr(KeyAscii)
                                Else
                                   If .Col = 3 Or .Col = 5 Or .Col = 6 Or .Col = 7 Then
                                      If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                                   End If
                                End If
                 End Select
            End With
            Exit Sub

errMshfDetalhesKeyPress:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro na celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub
End Sub


Private Sub txtCondicoesPagamento_GotFocus()
        With txtCondicoesPagamento
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCondicoesPagamento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
            SCondicaoDePagamento
            ComboSubGrupo.SetFocus
         End If
End Sub

Private Sub txtCondicoesPagamento_LostFocus()
        txtCondicoesPagamento.BackColor = IniColorLostFocus
End Sub

Private Sub txtContato_GotFocus()
         With txtContato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub txtContato_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtFone.SetFocus
End Sub

Private Sub txtContato_LostFocus()
         txtContato.BackColor = IniColorLostFocus
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Busca pelo Pedido..."
                   If Trim(txtAutomatico.Text) <> vbNullString Then
                      With rstOrcamentoFuros
                           If .RecordCount > 0 Then .MoveFirst
                              .Find "ID_OrcamentoFuros=" & txtAutomatico.Text
                              If Not .EOF Then SToLoad
                      End With
                    End If

        S_EndOFMessage
End Sub

Private Sub txtBairro_GotFocus()
         With txtBairro
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtBairro_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtCidade.SetFocus
End Sub

Private Sub txtBairro_LostFocus()
       txtBairro.BackColor = IniColorLostFocus
End Sub

Private Sub txtCidade_GotFocus()
        With txtCidade
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtCidade_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtContato.SetFocus
End Sub

Private Sub txtCidade_LostFocus()
         txtCidade.BackColor = IniColorLostFocus
End Sub

Private Sub txtCliente_GotFocus()
        With txtCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEndereco.SetFocus
End Sub

Private Sub txtCliente_LostFocus()
        txtCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtContrato_GotFocus()
        With txtContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actDataInicioContrato.SetFocus
End Sub

Private Sub txtContrato_LostFocus()
         txtContrato.BackColor = IniColorLostFocus
End Sub
Private Sub txtEndereco_GotFocus()
        With txtEndereco
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtEndereco_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBairro.SetFocus
End Sub

Private Sub txtEndereco_LostFocus()
        txtEndereco.BackColor = IniColorLostFocus
End Sub

Private Sub txtFaturamento_GotFocus()
        With txtFaturamento
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtFaturamento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtReferencia.SetFocus
End Sub

Private Sub txtFaturamento_LostFocus()
         txtFaturamento.BackColor = IniColorLostFocus
End Sub

Private Sub txtFone_GotFocus()
         With txtFone
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtFone_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObra.SetFocus
End Sub

Private Sub txtFone_LostFocus()
        txtFone.BackColor = IniColorLostFocus
End Sub

Private Sub txtIDCliente_Change()
On Error GoTo ErroIDCliente
        If txtIDCliente.Text <> vbNullString Then
            Dim rstCliente As New ADODB.Recordset
            Dim cmdCliente As New ADODB.Command
         
            Set cmdCliente.ActiveConnection = CnnConexao
                cmdCliente.CommandText = "SP_ReturnClientePorID"
            Set rstCliente = cmdCliente.Execute(, txtIDCliente.Text, adCmdStoredProc)
            With rstCliente
                   If .RecordCount > 0 Then
                       If Not IsNull(!Nome) Then txtCliente.Text = !Nome
                       If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                       If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                       If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                       If Not IsNull(!Contato) Then txtContato.Text = !Contato
                       If Not IsNull(!Telefone) Then txtFone.Text = !Telefone
                   End If
            End With
            rstCliente.Close
        End If
        
        S_EndOFMessage
        
ErroIDCliente:

End Sub

Private Sub txtObra_GotFocus()
        With txtObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub txtObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboVendedor.SetFocus
End Sub

Private Sub txtObra_LostFocus()
        txtObra.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservação_GotFocus()
         With txtObservação
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtObservação_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
                With MSHFlexGridOrcamento
                    .Col = 1: .SetFocus
                End With
         End If
End Sub

Private Sub txtObservação_LostFocus()
         txtObservação.BackColor = IniColorLostFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: SToReport
               Case vbKeyF5
                    If Shift = 1 Then
                       SToSearchNumber
                    Else
                       SToSearch
                    End If
               Case vbKeyF6: SToExclude
               Case vbKeyF7: SToSave
               Case vbKeyF8: SToNew
               Case vbKeyEscape: SToExit
               Case vbKeyHome: If Shift = 1 Then SToNextRegister
               Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
               Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
               Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
        End Select
End Sub

Private Sub Form_Load()
    
        On Error GoTo errGoForm_Load

        S_Message "Acionando Janela de Pedidos..."
                  Let VersaoWin = "Orçamentos de Furos"
                  Me.Left = (HBSLoc.Width - Me.Width) / 2
                  Me.Top = 60
                  Me.Caption = VersaoWin
                  
                  S_BackColor Me
                  vrtElaborado.BackColor = RGB(192, 223, 239)
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Eventos_OrcamentosFuros") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Eventos_OrcamentosFurosItens") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let sqlOrcamento = "Select * From Eventos_OrcamentosFuros " & _
                                     "Where (((Eventos_OrcamentosFuros.FlagExclusao)=False) and ((Eventos_OrcamentosFuros.ID_Empresa)=" & EmpresaID & ")) " & _
                                     "order by ID_OrcamentoFuros"

                  Let sqlOrcamentoEquipamento = "Select * From Eventos_OrcamentosFurosItens " & _
                                                "Where (((Eventos_OrcamentosFurosItens.FlagExclusao)=False) and ((Eventos_OrcamentosFurosItens.ID_Empresa)=" & EmpresaID & "))"

        S_Message "Abrindo o arquivo de Pedidos..."
                  Set rstOrcamentoFuros = CreateObject("ADODB.RecordSet")
                  Set rstOrcamentoFuros.ActiveConnection = CnnConexao
                  rstOrcamentoFuros.Open sqlOrcamento, , adOpenKeyset, adCmdTable

        S_Message "Abrindo o arquivo de Pedidos Equipamentos..."
                  Set rstOrcamentoFurosItens = CreateObject("ADODB.RecordSet")
                  Set rstOrcamentoFurosItens.ActiveConnection = CnnConexao
                  rstOrcamentoFurosItens.Open sqlOrcamentoEquipamento, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  S_ShotCutKeyBaseboard rstOrcamentoFuros.AbsolutePosition, rstOrcamentoFuros.RecordCount, Me
                  SGradeTitulo
                  
        S_Message "Carregar combos"
                  SCombos
    
                  
        S_Message "Posicionamento de registro..."
                  SPosicionamento
                  SToNew
                  txtCliente.SetFocus
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
GoF_ResearchTables:
        S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

        On Error Resume Next
        rstOrcamentoFuros.Close
        Set rstOrcamentoFuros = Nothing
        rstOrcamentoFurosItens.Close
        Set rstOrcamentoFurosItens = Nothing

End Sub

Private Sub SGradeTitulo()
        With MSHFlexGridOrcamento
             .Clear: .Rows = 2: .Cols = 9: .Row = 0
             .Col = 0: .ColWidth(0) = 0
             .Col = 1: .Text = "Qtde.": .ColWidth(1) = 700: .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .Text = "Codigo": .ColWidth(2) = 900: .ColAlignment(2) = flexAlignLeftCenter
             .Col = 3: .Text = "Descricao": .ColWidth(3) = 3530: .ColAlignment(3) = flexAlignLeftCenter
             .Col = 4: .Text = "Observação": .ColWidth(4) = 2050: .ColAlignment(4) = flexAlignLeftCenter
             .Col = 5: .Text = "Profundidade": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignRightCenter
             .Col = 6: .Text = "Preço": .ColWidth(6) = 1000: .ColAlignment(6) = flexAlignRightCenter
             .Col = 7: .Text = "Unitario": .ColWidth(7) = 1000: .ColAlignment(7) = flexAlignRightCenter
             .Col = 8: .Text = "Total": .ColWidth(8) = 1000: .ColAlignment(8) = flexAlignRightCenter
             .Row = 1: .Col = 2
         End With
         S_EndOFMessage
End Sub

Private Sub txtReferencia_GotFocus()
         With txtReferencia
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtReferencia_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtTaxaEstadia.SetFocus
End Sub

Private Sub txtReferencia_LostFocus()
        txtReferencia.BackColor = IniColorLostFocus
End Sub

Private Sub txtTaxaEstadia_GotFocus()
        With txtTaxaEstadia
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtTaxaEstadia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              If txtTaxaEstadia.Text = vbNullString Then txtTaxaEstadia.Text = "0,00"
              txtTaxaEstadia.Text = Format(txtTaxaEstadia.Text, cMaskCurrency)
              LabelTaxaEstadia.Caption = txtTaxaEstadia.Text
              SCalculoTotalNaGrade
              txtTaxaMobilizacao.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtTaxaEstadia_LostFocus()
        txtTaxaEstadia.BackColor = IniColorLostFocus
End Sub

Private Sub txtTaxaMobilizacao_GotFocus()
         With txtTaxaMobilizacao
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtTaxaMobilizacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              If txtTaxaMobilizacao.Text = vbNullString Then txtTaxaMobilizacao.Text = "0,00"
              txtTaxaMobilizacao.Text = Format(txtTaxaMobilizacao.Text, cMaskCurrency)
              LabelTaxaMobilizacao.Caption = txtTaxaMobilizacao.Text
              SCalculoTotalNaGrade
              txtHorarioAdicional.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtTaxaMobilizacao_LostFocus()
        txtTaxaMobilizacao.BackColor = IniColorLostFocus
End Sub


Private Sub txtHorarioAdicional_GotFocus()
        With txtHorarioAdicional
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtHorarioAdicional_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              If txtHorarioAdicional.Text = vbNullString Then txtHorarioAdicional.Text = "0"
              txtHorarioAdicional.Text = Format(txtHorarioAdicional.Text, cMaskCurrency)
              LabelHorarioAdicional.Caption = txtHorarioAdicional.Text
              SCalculoTotalNaGrade
              txtValorDesconto.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtHorarioAdicional_LostFocus()
         txtHorarioAdicional.BackColor = IniColorLostFocus
End Sub


Private Sub txtValorDesconto_GotFocus()
         With txtValorDesconto
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtValorDesconto_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
              If txtValorDesconto.Text = vbNullString Then txtValorDesconto.Text = "0,00"
              txtValorDesconto.Text = Format(txtValorDesconto.Text, cMaskCurrency)
              LabelDesconto.Caption = txtValorDesconto.Text
              SCalculoTotalNaGrade
              txtContrato.SetFocus
          ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
          End If
End Sub

Private Sub txtValorDesconto_LostFocus()
         txtValorDesconto.BackColor = IniColorLostFocus
End Sub

