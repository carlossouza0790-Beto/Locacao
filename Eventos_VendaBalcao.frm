VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form EventosPedidosBalcao 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pedidos Balcão"
   ClientHeight    =   10950
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   19845
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10950
   ScaleWidth      =   19845
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FramePDV 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6375
      Index           =   0
      Left            =   11760
      TabIndex        =   21
      Top             =   1200
      Width           =   8055
      Begin VB.TextBox txtTotalComanda 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   27.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   900
         Left            =   4320
         Locked          =   -1  'True
         TabIndex        =   38
         Text            =   "0,00"
         Top             =   5280
         Width           =   3660
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPDV 
         Height          =   4815
         Left            =   120
         TabIndex        =   22
         Top             =   240
         Width           =   7815
         _ExtentX        =   13785
         _ExtentY        =   8493
         _Version        =   393216
         ForeColor       =   65535
         FixedCols       =   0
         BackColorFixed  =   16711680
         ForeColorSel    =   65535
         BackColorBkg    =   16777215
         BackColorUnpopulated=   16777215
         FocusRect       =   2
         GridLines       =   0
         GridLinesFixed  =   0
         GridLinesUnpopulated=   1
         BorderStyle     =   0
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Label LblTotal 
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   36
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   915
         Left            =   0
         TabIndex        =   39
         Top             =   5280
         Width           =   11925
      End
   End
   Begin VB.Frame FramePDV 
      BackColor       =   &H00E0E0E0&
      Height          =   1755
      Index           =   1
      Left            =   0
      TabIndex        =   19
      Top             =   7560
      Width           =   19665
      Begin VB.TextBox vrtName 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   1
         EndProperty
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   36
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   1365
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   100
         TabIndex        =   20
         Top             =   240
         Width           =   19320
      End
   End
   Begin VB.Frame FramePDV 
      Height          =   1695
      Index           =   2
      Left            =   0
      TabIndex        =   16
      Top             =   1200
      Width           =   11745
      Begin VB.TextBox txtCodigoBarra 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   36
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1005
         Left            =   120
         TabIndex        =   17
         ToolTipText     =   "Enter Barcode"
         Top             =   480
         Width           =   11550
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Informe o Código de Barras do Produto:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   7
         Left            =   90
         TabIndex        =   18
         Top             =   240
         Width           =   4305
      End
   End
   Begin VB.TextBox vrtData 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   15600
      TabIndex        =   15
      Top             =   10605
      Width           =   1320
   End
   Begin VB.TextBox vrtHora 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   18240
      MaxLength       =   15
      TabIndex        =   14
      Top             =   10605
      Width           =   1320
   End
   Begin VB.TextBox vrtValorTotal 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   900
      Left            =   240
      Locked          =   -1  'True
      TabIndex        =   13
      Text            =   "0,00"
      Top             =   5880
      Width           =   4020
   End
   Begin VB.TextBox txtIDVendas 
      Height          =   495
      Left            =   0
      TabIndex        =   12
      Top             =   3000
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Timer TimerHora 
      Interval        =   1000
      Left            =   120
      Top             =   8280
   End
   Begin VB.TextBox vrtOperador 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   13440
      TabIndex        =   11
      Top             =   11325
      Visible         =   0   'False
      Width           =   1800
   End
   Begin VB.Frame FrameCPF 
      Caption         =   "CPF do Cliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   2415
      Left            =   6000
      TabIndex        =   7
      Top             =   10160
      Visible         =   0   'False
      Width           =   6495
      Begin VB.TextBox txtCPF 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         TabIndex        =   8
         ToolTipText     =   "Informe o CPF do Cliente"
         Top             =   480
         Width           =   6135
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   11
         Left            =   4080
         TabIndex        =   9
         ToolTipText     =   "Nao confirma Informação"
         Top             =   1680
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   1085
         Caption         =   "Não Confirma"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_VendaBalcao.frx":0000
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   10
         Left            =   1440
         TabIndex        =   10
         ToolTipText     =   "Confirma Informação"
         Top             =   1680
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1085
         Caption         =   "Confirma"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_VendaBalcao.frx":0452
         BackColor       =   14215660
         ForeColor       =   8388608
      End
   End
   Begin VB.Frame FrameDevolucaoProdutos 
      Caption         =   "Devolução de Produtos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   2775
      Left            =   5880
      TabIndex        =   3
      Top             =   10000
      Visible         =   0   'False
      Width           =   9855
      Begin VB.TextBox TxtProdutoDevolvido 
         Alignment       =   1  'Right Justify
         BackColor       =   &H000000C0&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   36
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1125
         Left            =   150
         TabIndex        =   4
         ToolTipText     =   "Enter Barcode"
         Top             =   720
         Width           =   9630
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   1
         Left            =   7680
         TabIndex        =   5
         ToolTipText     =   "Retorna a Venda"
         Top             =   2040
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   1085
         Caption         =   "Retorna a Venda"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_VendaBalcao.frx":076C
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Informe o Código de Barras do Produto Devolvido:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   480
         Width           =   5445
      End
   End
   Begin VB.TextBox vrtQuantidade 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   900
      Left            =   7680
      MaxLength       =   10
      TabIndex        =   2
      Text            =   "0,00"
      ToolTipText     =   "input quantity here"
      Top             =   3360
      Width           =   4020
   End
   Begin VB.TextBox vrtValorUnitario 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   900
      Left            =   7680
      Locked          =   -1  'True
      TabIndex        =   1
      Text            =   "0,00"
      Top             =   5880
      Width           =   4020
   End
   Begin VB.TextBox vrtTotalItem 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   900
      Left            =   7740
      Locked          =   -1  'True
      TabIndex        =   0
      Text            =   "0,00"
      Top             =   4680
      Width           =   4020
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   2
      Left            =   2640
      TabIndex        =   23
      Top             =   9480
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1085
      Caption         =   "F2 - CPF"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   14215660
      ForeColor       =   16777215
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   5
      Left            =   4560
      TabIndex        =   24
      Top             =   9480
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1085
      Caption         =   "F5 - Inicia"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   14215660
      ForeColor       =   16777215
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   6
      Left            =   6480
      TabIndex        =   25
      Top             =   9480
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1085
      Caption         =   "F6 - Busca"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   14215660
      ForeColor       =   16777215
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   7
      Left            =   8400
      TabIndex        =   26
      Top             =   9480
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1085
      Caption         =   "F7 - Cancela"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   14215660
      ForeColor       =   16777215
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   9
      Left            =   10320
      TabIndex        =   27
      Top             =   9480
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1085
      Caption         =   "F9 - Sair"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   14215660
      ForeColor       =   16777215
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   0
      Left            =   720
      TabIndex        =   28
      Top             =   9480
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1085
      Caption         =   "F1 - Devolução"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   14215660
      ForeColor       =   16777215
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonTitulo 
      Height          =   975
      Index           =   1
      Left            =   0
      TabIndex        =   37
      Top             =   0
      Width           =   19815
      _ExtentX        =   34951
      _ExtentY        =   1720
      Caption         =   "PEDIDOS BALCÃO"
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
   Begin VB.Label LabelPDV 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Operador:"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Index           =   10
      Left            =   9000
      TabIndex        =   36
      Top             =   10845
      Visible         =   0   'False
      Width           =   1395
   End
   Begin VB.Label LabelPDV 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Hora:"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Index           =   12
      Left            =   17445
      TabIndex        =   35
      Top             =   10605
      Width           =   705
   End
   Begin VB.Label LabelPDV 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Data:"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Index           =   11
      Left            =   14790
      TabIndex        =   34
      Top             =   10605
      Width           =   675
   End
   Begin VB.Label LabelCliente 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   270
      Left            =   120
      TabIndex        =   33
      Top             =   10365
      Width           =   270
   End
   Begin VB.Label Label2 
      Caption         =   "TOTAL:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   735
      Left            =   240
      TabIndex        =   32
      Top             =   5280
      Width           =   2295
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Quantidade:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   7680
      TabIndex        =   31
      Top             =   3120
      Width           =   1335
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Preço :"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   7680
      TabIndex        =   30
      Top             =   5640
      Width           =   750
   End
   Begin VB.Label LabelPDV 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Total do Item:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   15
      Left            =   7680
      TabIndex        =   29
      Top             =   4440
      Width           =   1365
   End
End
Attribute VB_Name = "EventosPedidosBalcao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim fso As New FileSystemObject
Dim EmpresaID As String
Dim Devolucao As Boolean
Dim PathLicenca As String
Dim lFoundDataBase As Boolean
Dim VersaoWin As String
Dim FlagPrimeiraVez As Boolean
Dim IDCaixa As Integer
Private CodigoCliente As Integer
Private CodigoProduto As Integer
Private NomeCliente As String
Private IDCliente As Integer
Private Qtde As Double
Private CodigoBarraCompleto As String
Private vrtValorDevolucao As Double
Private vrtValorBalanca As Double
Private CalculaQtdade As Boolean
Private ClFrenteDeCaixa As New ClFrenteDeCaixa

Public Property Let wCodigoCliente(ByVal vNewValue As Integer)
       CodigoCliente = vNewValue
End Property
Public Property Let wNomeCliente(ByVal vNewValue As String)
       NomeCliente = vNewValue
End Property
Public Property Let letFlagPrimeiraVez(ByVal vNewValue As Boolean)
       FlagPrimeiraVez = vNewValue
       SToNew
End Property
Public Property Let letExcluirItem(ByVal vNewValue As Integer)
       SToExcludeIten vNewValue
End Property
Public Property Let letConsultaPreco(ByVal vNewValue As String)
       txtCodigoBarra.Text = Trim(txtCodigoBarra) & vNewValue
       SCallProduto txtCodigoBarra.Text
End Property
Public Property Get getProdutos() As String
       Dim ForProdutos As Integer
       Dim ListaDeProdutos As String
       With MSHFlexGridPDV
            For ForProdutos = 1 To .Rows - 1
                ListaDeProdutos = ListaDeProdutos & .TextMatrix(ForProdutos, 0) & "/" & .TextMatrix(ForProdutos, 3) & "/" & .TextMatrix(ForProdutos, 6) & ";"
            Next
       End With
       
       getProdutos = ListaDeProdutos
End Property



Private Sub SToIniciaVenda()
        If txtIDVendas.Text <> vbNullString Then
           'Cancelando a venda tem que cancelar o pedido e seus itens
           CnnConexao.Execute "Delete from PDV_VENDAS where ID_PDVVendas = " & txtIDVendas.Text
           
           CnnConexao.Execute "Delete * from PDV_VendasItens where ID_PDVVendas = " & txtIDVendas.Text
        
        End If
        vrtValorDevolucao = "0,00"
        vrtQuantidade.Text = vbNullString
        vrtValorTotal.Text = vbNullString
        vrtValorUnitario.Text = vbNullString
        vrtTotalItem.Text = vbNullString
        txtIDVendas.Text = vbNullString
        TxtProdutoDevolvido.Text = vbNullString
        txtCodigoBarra.Text = vbNullString
        txtCPF.Text = vbNullString
                
        MSHFlexGridPDV.Clear
        STituloGrade
        FlagPrimeiraVez = True
        vrtName.Text = "CAIXA LIVRE - PASSE O ITEM"
        vrtName.Alignment = 2
        txtCodigoBarra.Enabled = True
        txtCodigoBarra.SetFocus

End Sub
Private Sub SToNew()
        On Error GoTo errGoSToNew
        
        vrtValorDevolucao = "0,00"
        vrtQuantidade.Text = vbNullString
        vrtValorTotal.Text = vbNullString
        vrtValorUnitario.Text = vbNullString
        vrtTotalItem.Text = vbNullString
        txtIDVendas.Text = vbNullString
        TxtProdutoDevolvido.Text = vbNullString
        txtCodigoBarra.Text = vbNullString
        txtCPF.Text = vbNullString
                
        MSHFlexGridPDV.Clear
        STituloGrade
        FlagPrimeiraVez = True
        vrtName.Text = "CAIXA LIVRE - PASSE O ITEM"
        vrtName.Alignment = 2
        txtCodigoBarra.Enabled = True
        txtCodigoBarra.SetFocus
        
errGoSToNew:
        S_EndOFMessage
End Sub
Private Function SToExcludeIten(argItem As Integer) As Boolean
        Dim CountForRow As Integer
        Dim CountForCol As Integer
        Dim FlagExcluindo As Boolean
        
        On Error GoTo errSToExcludeIten
        With MSHFlexGridPDV
            For CountForRow = 1 To .Rows - 1
                If Val(.TextMatrix(CountForRow, 1)) = argItem Then
                   Let FlagExcluindo = True
                   
                   'localizando a linha a excluir
                   .TopRow = argItem
                   .Row = argItem
                   For CountForCol = 0 To .Cols - 1
                       .Col = CountForCol
                       .CellBackColor = vbRed
                   Next
                   .TextMatrix(CountForRow, 6) = "EX"
                   .Row = CountForRow
                   
                   'Exclui na base
                   CnnConexao.Execute ("Update PDV_VendasItens Set FlagExclusao=True " & _
                                       "Where PDV_VendasItens.ID_PDVVendas=" & txtIDVendas.Text & " AND PDV_VendasItens.Item=" & argItem)
                   'Exit For
                End If
            Next
        End With
        
        If FlagExcluindo Then
           SCalculaGrade
        Else
            vrtName.Text = "ITEM NÃO ENCONTRADO."
        End If
        SToExcludeIten = True
        txtCodigoBarra.SetFocus
        Exit Function
        
errSToExcludeIten:
        SToExcludeIten = False
End Function

Private Sub SToSave(argString As String, argProduto As Integer, argItem As Integer)
        On Error GoTo ErrorSToSave


        Select Case argString
               Case "Principal"
                    Dim rstVendas As New ADODB.Recordset
                    Dim SelectSQL As String
                    
                    SelectSQL = "Select * from PDV_Vendas " & _
                                "Where PDV_Vendas.FlagExclusao=False and PDV_Vendas.ID_Empresa=1"
                    
                    Set rstVendas = CreateObject("ADODB.Recordset")
                        rstVendas.ActiveConnection = CnnConexao
                    rstVendas.Open SelectSQL, , adOpenKeyset, adCmdTable
                    
                    sRegistraLogErros 0, "Abrindo arquivo Vendas", "SToSave"
                     
                    With rstVendas
                         If txtIDVendas.Text = vbNullString Then
                            .AddNew
                         End If
                         !ID_Empresa = EmpresaID
                         !ID_Cliente = 0
                         !ID_FormaPagamento = 0
                         !Total = 0
                         !Usuario = UsuarioLogado
                         !CPF = pCPF
                         .Update
                         pCPF = vbNullString
                         txtIDVendas.Text = !ID_PDVVendas
                         
                         .Close
                    End With
                    sRegistraLogErros 0, "Gravou cabeça de Vendas", "SToSave"
                    
                    Set rstVendas = Nothing
                    SToSave "Item", CodigoProduto, argItem
               Case "Item"
                    Dim rstVendasItem As New ADODB.Recordset
                    Dim SelectItemSQL As String
                    
                    SelectItemSQL = "Select * from PDV_VendasItens " & _
                                    "Where (((PDV_VendasItens.FlagExclusao)=False) " & _
                                    "and ((PDV_VendasItens.ID_PDVVendas)=" & txtIDVendas.Text & "))"
                    
                    Set rstVendasItem = CreateObject("ADODB.Recordset")
                        rstVendasItem.ActiveConnection = CnnConexao
                    rstVendasItem.Open SelectItemSQL, , adOpenKeyset, adCmdTable
                    sRegistraLogErros 0, "Abrindo arquivo Vendas Itens", "SToSave"
                    With rstVendasItem
                         .AddNew
                         !ID_PDVVendas = txtIDVendas.Text
                         !Item = argItem
                         !ID_Produto = argProduto
                         !Quantidade = IIf(vrtQuantidade.Text = vbNullString, 1, Replace(Replace(vrtQuantidade.Text, ".", ""), ",", "."))
                         !ValorUnitario = CDbl(vrtValorUnitario.Text)
                         !ValorTotal = CDbl(vrtQuantidade.Text) * CDbl(vrtValorUnitario.Text)
                         !DataCadastro = Date
                         .Update
                         
                         .Close
                    End With
                    
                    Set rstVendasItem = Nothing
                    sRegistraLogErros 0, "Gravou Vendas ItensR", "SToSave"
        End Select
         sRegistraLogErros 0, "Venda gravada", "SToSave"
        
        Exit Sub
        
        
ErrorSToSave:
     S_ErroBox "Houve um erro ao salvar os itens na tabela de Vendas", _
               "Verifique se as informações estão corretas no cadastro de produtos", _
               "Validação de Campos - Gravar no banco de dados..."
End Sub

Private Sub SCalculaGrade()
        Dim CountFor As Integer
        
        vrtValorDevolucao = "0,00"
        vrtValorTotal.Text = "0,00"
        With MSHFlexGridPDV
             For CountFor = 1 To .Rows - 1
                 If .TextMatrix(CountFor, 6) <> "EX" And .TextMatrix(CountFor, 6) <> "DE" Then
                    vrtValorTotal.Text = CDbl(vrtValorTotal.Text) + CDbl(.TextMatrix(CountFor, 5))
                    sRegistraLogErros 0, "vrtValorTotal.Text = " & Str(CDbl(vrtValorTotal.Text) + CDbl(.TextMatrix(CountFor, 5))), "SCalculaGrade"
                 End If
                 If .TextMatrix(CountFor, 6) = "DE" Then
                     vrtValorDevolucao = CDbl(vrtValorDevolucao) + CDbl(.TextMatrix(CountFor, 5))
                      sRegistraLogErros 0, "vrtValorDevolucao =  " & Str(.TextMatrix(CountFor, 5)), "SCalculaGrade"
                 End If
             Next
             vrtValorTotal.Text = Format(vrtValorTotal.Text, cMaskCurrency)
             sRegistraLogErros 0, "vrtValorTotal.Text =  " & Str(vrtValorTotal.Text), "SCalculaGrade"
        End With
End Sub

Private Sub SCallProduto(argCodigoBarra As String)

        Dim QuantidadeE As Double
        Dim CodigoPassado As String
        Dim CountFor As Integer
                     
        If argCodigoBarra = vbNullString Then
           vrtName.Text = "Produto não Informado no Painel de Venda"
           Exit Sub
        End If
        
        If InStr(1, argCodigoBarra, "*") > 0 Then
           QuantidadeE = Format(Left(argCodigoBarra, InStr(1, argCodigoBarra, "*") - 1), cMaskCurrencyTree)
           sRegistraLogErros 0, "QuantidadeE " & Str(QuantidadeE), "SCallProduto"
           CodigoPassado = Mid(argCodigoBarra, InStr(1, argCodigoBarra, "*") + 1, Len(argCodigoBarra) - InStr(1, argCodigoBarra, "*"))
        Else
           QuantidadeE = 1
           CodigoPassado = argCodigoBarra
        End If
        
        Dim rstCallProduto As New ADODB.Recordset
        Dim cmdCallProduto As New ADODB.Command
        
        Set cmdCallProduto.ActiveConnection = CnnConexao
            cmdCallProduto.CommandText = "SPPDV_ReturnProdutos"
        Set rstCallProduto = cmdCallProduto.Execute(, Array(CodigoPassado, EmpresaID), adCmdStoredProc)
        With rstCallProduto
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                vrtName.Text = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                vrtValorUnitario.Text = Format(!ValorCusto, cMaskCurrency)
                vrtQuantidade.Text = Format(QuantidadeE, cMaskCurrencyTree)
                vrtTotalItem.Text = Format(CDbl(vrtValorUnitario.Text) * QuantidadeE, cMaskCurrency)
                If CalculaQtdade Then
                      QuantidadeE = Format(vrtValorBalanca / !ValorCusto, cMaskCurrencyTree)
                      vrtQuantidade = Format(QuantidadeE, cMaskCurrencyTree)
                      
                      vrtTotalItem.Text = Format(!ValorCusto * QuantidadeE, cMaskCurrency)
                      CalculaQtdade = False
                End If
                
                MSHFlexGridPDV.AddItem vbNullString
                MSHFlexGridPDV.TextMatrix(MSHFlexGridPDV.Rows - 1, 0) = !ID_Produto
                MSHFlexGridPDV.TextMatrix(MSHFlexGridPDV.Rows - 1, 1) = MSHFlexGridPDV.Rows - 1
                MSHFlexGridPDV.TextMatrix(MSHFlexGridPDV.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                MSHFlexGridPDV.TextMatrix(MSHFlexGridPDV.Rows - 1, 3) = Format(QuantidadeE, cMaskCurrencyTree)
                If txtCodigoBarra.Text = "0000" Then
                        MSHFlexGridPDV.TextMatrix(MSHFlexGridPDV.Rows - 1, 4) = Format(vrtValorBalanca, cMaskCurrency)
                        MSHFlexGridPDV.TextMatrix(MSHFlexGridPDV.Rows - 1, 5) = Format(vrtValorBalanca * QuantidadeE, cMaskCurrency)
                Else
                        MSHFlexGridPDV.TextMatrix(MSHFlexGridPDV.Rows - 1, 4) = Format(!ValorCusto, cMaskCurrency)
                        MSHFlexGridPDV.TextMatrix(MSHFlexGridPDV.Rows - 1, 5) = Format(!ValorCusto * QuantidadeE, cMaskCurrency)
                End If
                'Movimenta a coluna
                Dim IrParaColuna As String
                Dim ForColunas As Integer
                With MSHFlexGridPDV
                    For ForColunas = 1 To .Rows - 1
                         .SetFocus
                         SendKeysA 34, True
                         
                         If Devolucao Then
                            'localizando a linha de Devolucao
                            .TopRow = MSHFlexGridPDV.Rows - 1
                            .Row = MSHFlexGridPDV.Rows - 1
                            For CountFor = 0 To .Cols - 1
                                .Col = CountFor
                                .CellBackColor = vbGreen
                            Next
                            .TextMatrix(.Rows - 1, 6) = "DE"
                            '.Row = CountFor
                         End If
                     Next
                End With
                
 
                CodigoProduto = !ID_Produto
                
                SCalculaGrade
                
                ' Impressão item a item
'                If IniToPrinterItemAItem Then
'                    Set ClFrenteDeCaixa = New ClFrenteDeCaixa
'                    With ClFrenteDeCaixa
'                         .letPathDataBase = IniPathDataBase
'                         .letIDEmpresa = EmpresaID
'                         .letItem = MSHFlexGridPDV.Rows - 1
'                         .letCodBarra = txtCodigoBarra.Text
'                         .letProduto = MSHFlexGridPDV.TextMatrix(MSHFlexGridPDV.Rows - 1, 2)
'                         .letQuantidade = Format(QuantidadeE, cMaskCurrencyTree)
'                         .letVlUnitario = MSHFlexGridPDV.TextMatrix(MSHFlexGridPDV.Rows - 1, 4)
'                         .letVlTotal = MSHFlexGridPDV.TextMatrix(MSHFlexGridPDV.Rows - 1, 5)
'                         .letObservacao = vbNullString
'                         .letFlagCabecalho = FlagPrimeiraVez
'                         .ImprimirCupom
'                    End With
'                    FlagPrimeiraVez = False
'                End If
             Else
                vrtName.Text = "Produto não Cadastrado"
                With txtCodigoBarra
                     .Text = vbNullString
                     .SetFocus
                End With
                Exit Sub
             End If
             
             '--- Salva o item
             If txtIDVendas.Text = vbNullString Then
                SToSave "Principal", 0, MSHFlexGridPDV.Rows - 1
             Else
                SToSave "Item", CodigoProduto, MSHFlexGridPDV.Rows - 1
             End If
             
             sRegistraLogErros 0, "preparando para lançar proximo produto", "SCallProduto"
             
             txtCodigoBarra.Text = vbNullString
             txtCodigoBarra.SetFocus
        End With
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub STituloGrade()
        With MSHFlexGridPDV
            .Clear: .Rows = 1: .Cols = 7: .Row = 0
            .Col = 0: .Text = vbNullString: .ColWidth(0) = 0
            .Col = 1: .Text = "Item": .ColWidth(1) = 600: .ColAlignment(1) = flexAlignRightCenter
            .Col = 2: .Text = "Descrição": .ColWidth(2) = 3800: .ColAlignment(2) = flexAlignLeftCenter
            .Col = 3: .Text = "Qtde": .ColWidth(3) = 1000: .ColAlignment(3) = flexAlignRightCenter
            .Col = 4: .Text = "Preço": .ColWidth(4) = 1000: .ColAlignment(4) = flexAlignRightCenter
            .Col = 5: .Text = "Total": .ColWidth(5) = 1000: .ColAlignment(5) = flexAlignRightCenter
            .Col = 6: .Text = vbNullString: .ColWidth(6) = 0
        End With
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
                Case vbKeyF1
                    FrameDevolucaoProdutos.Visible = True
                    TxtProdutoDevolvido.Text = vbNullString
                    TxtProdutoDevolvido.SetFocus
                Case vbKeyF2 'Informa CPF do Cliente
                      FrameCPF.Visible = True
                      txtCPF.SetFocus
            
               Case vbKeyF5
                    SToIniciaVenda
               Case vbKeyF6
                    EventosPedidosBalcaoConsulta.Show
               Case vbKeyF7 'Excluir item
                    If txtIDVendas.Text <> vbNullString Then
                        If CDbl(vrtValorTotal.Text) > 0 Then
                           EventosPedidosBalcaoExcluirItens.Show vbModal
                        End If
                     Else
                        vrtName.Text = "NÃO EXISTE ITEM LANÇADO."
                     End If
               Case vbKeyF9
                    If MSHFlexGridPDV.Rows >= 2 Then
                         MsgBox "Há produtos lançados na venda. Reinicie (F5) ou Feche (F8) a Venda."
                         Exit Sub
                    Else
                         SToExit
                    End If
               Case vbKeyF10:  Me.Enabled = False: ConsultaSimples.Show
        End Select
End Sub

Private Sub Form_Load()
       On Error GoTo errGoForm_Load
        EmpresaID = 1
        UsuarioLogado = "Loja"
        
        Let VersaoWin = "V1.0.0.1 "
        Show
        Me.WindowState = vbMaximized
        Me.AutoRedraw = True
        Screen.MousePointer = vbHourglass

        S_BackColorPDV Me
        
        'vrtName.BackColor = RGB(128, 170, 217)
        vrtName.BackColor = RGB(50, 50, 205)
        vrtQuantidade.BackColor = RGB(50, 50, 205)
        vrtValorTotal.BackColor = RGB(50, 50, 205)
        vrtValorUnitario.BackColor = RGB(50, 50, 205)
        vrtTotalItem.BackColor = RGB(50, 50, 205)
        vrtData.BackColor = RGB(50, 50, 205)
        vrtHora.BackColor = RGB(50, 50, 205)
        vrtOperador.BackColor = RGB(50, 50, 205)
        
        With MSHFlexGridPDV
             .GridColor = RGB(50, 50, 205)
             .BackColor = RGB(50, 50, 205)
        End With
        
        vrtData.Text = Format(Date, cMaskDateFour)
        vrtName.Text = "CAIXA LIVRE - PASSE O ITEM"
        vrtName.Alignment = 2
                   
        STituloGrade

        SetImpressoraLocalSistema ("MP-4200 TH")

        S_EndOFMessagePDV Me
        txtCodigoBarra.SetFocus
        
        Exit Sub

GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            Exit Sub

errGoForm_Load:
        S_EndOFMessagePDV Me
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
        Dim aForm As Form
        
        On Error Resume Next

        If MsgBox("Deseja Realmente Sair do Sistema?", vbInformation + vbYesNo, "Sair do Sistema...") = vbYes Then
           For Each aForm In Forms
               Unload aForm
           Next
           CnnConexao.Close
           Set CnnConexao = Nothing
           Cancel = False
        Else
           Cancel = True
        End If

        Exit Sub
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
               Case 0
                    FrameDevolucaoProdutos.Visible = True
                    TxtProdutoDevolvido.Text = vbNullString
                    TxtProdutoDevolvido.SetFocus
                Case 1
                    FrameDevolucaoProdutos.Visible = False
                    txtCodigoBarra.SetFocus
               Case 2  'Informa CPF do Cliente
                      FrameCPF.Visible = True
                      txtCPF.SetFocus
               Case 5
                    SToIniciaVenda
               Case 6
                    EventosPedidosBalcaoConsulta.Show
               Case 7 'Excluir item
                    If txtIDVendas.Text <> vbNullString Then
                        If CDbl(vrtValorTotal.Text) > 0 Then
                           EventosPedidosBalcaoExcluirItens.Show vbModal
                        End If
                     Else
                        vrtName.Text = "NÃO EXISTE ITEM LANÇADO."
                     End If
               Case 9
                    If MSHFlexGridPDV.Rows >= 2 Then
                         MsgBox "Há produtos lançados na venda. Reinicie (F5) ou Feche (F8) a Venda."
                         Exit Sub
                    Else
                         SToExit
                    End If
               Case 11
                       pCPF = txtCPF.Text
                       txtCPF.Text = vbNullString
                       FrameCPF.Visible = False
                       txtCodigoBarra.SetFocus
               Case 12: FrameCPF.Visible = False
        End Select
End Sub

Private Sub TimerHora_Timer()
        vrtHora.Text = time
End Sub


Private Sub txtCodigoBarra_GotFocus()
        With txtCodigoBarra
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        LabelCliente.Caption = NomeCliente
End Sub

Private Sub txtCodigoBarra_KeyPress(KeyAscii As Integer)
        On Error GoTo ErrorCodigoBarras

        
                If KeyAscii = vbKeyReturn Then
                   If Len(Trim(txtCodigoBarra.Text)) = 13 And Left(txtCodigoBarra.Text, 1) = "2" Then
                       
                       CodigoBarraCompleto = txtCodigoBarra.Text
                       txtCodigoBarra.Text = Mid(txtCodigoBarra.Text, 2, 4)
                       vrtValorBalanca = Mid(CodigoBarraCompleto, 8, 3) & "," & Mid(CodigoBarraCompleto, 11, 2)
                       sRegistraLogErros 0, "Valor da Balança" & Str(vrtValorBalanca), "txtCodigoBarra_KeyPress"
                       
                       If txtCodigoBarra.Text = "0000" Then
                             CalculaQtdade = False
                       Else
                             CalculaQtdade = True
                       End If
                   Else
                
                        If InStr(1, txtCodigoBarra, "*") > 0 Then
                            Qtde = 0
                            Qtde = Format(Left(txtCodigoBarra, InStr(1, txtCodigoBarra, "*") - 1), cMaskCurrencyTree)
                            txtCodigoBarra.Text = Mid(txtCodigoBarra, InStr(1, txtCodigoBarra, "*") + 1, Len(txtCodigoBarra) - InStr(1, txtCodigoBarra, "*"))
                            
                            txtCodigoBarra.Text = Qtde & "*" & txtCodigoBarra.Text
                        Else
                             If UCase(Left(txtCodigoBarra.Text, 3)) <> "CLI" Then txtCodigoBarra.Text = txtCodigoBarra.Text
                        End If
                   End If
                   
                   SCallProduto txtCodigoBarra.Text
                End If
       Exit Sub
       
ErrorCodigoBarras:
       S_ErroBox "Houve um erro ao lançar o Codigo de Barras", _
                 "Verifique se as informações estão corretas no cadastro de produtos", _
                 "Validação de Campos - Codigo de Barras..."
      txtCodigoBarra.SetFocus
                             

End Sub

Private Sub txtCodigoBarra_LostFocus()
        txtCodigoBarra.BackColor = IniColorLostFocus
End Sub

Private Sub txtCPF_GotFocus()
         With txtCPF
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCPF_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                If FCliente("CPF") Then
                    mcroundbuttonMenu(1).SetFocus
                Else
                    txtCPF.SetFocus
                End If
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCPF_LostFocus()
        txtCPF.BackColor = IniColorLostFocus
End Sub

Private Function FCliente(aField As String) As Boolean
        Dim Flag As Boolean

        Let Flag = True
        Select Case aField
               
               Case "CPF"
                    If Trim(txtCPF.Text) <> vbNullString Then
                       If Len(F_OnlyNumbers(txtCPF.Text)) = 11 Then
                          If Not Is_CPF(F_OnlyNumbers(txtCPF.Text)) Then
                             S_ErroBox "O CPF é invalido", _
                                           "Pela conferencia dos numeros que compõem o CPF, não há validação dos digitos.  Verifique erros de digitação", _
                                           "Validação de Campos - CPF..."
                             Flag = False
                          Else
                              If Len(txtCPF.Text) = 11 Then txtCPF.Text = Left(txtCPF.Text, 3) + "." + Mid(txtCPF.Text, 4, 3) + "." + Mid(txtCPF.Text, 7, 3) + "-" + Right(txtCPF.Text, 2)
                          End If
                       Else
                           If Not Is_CNPJ(F_OnlyNumbers(txtCPF.Text)) Then
                              S_ErroBox "O CNPJ é invalido", _
                                            "Pela conferencia dos numeros que compõem o CNPJ, não há validação dos digitos.  Verifique erros de digitação.", _
                                            "Validação de Campos"
                              Flag = False
                           Else
                               If Len(txtCPF.Text) = 14 Then txtCPF.Text = Left(txtCPF.Text, 2) + "." + Mid(txtCPF.Text, 3, 3) + "." + Mid(txtCPF.Text, 6, 3) + "/" + Mid(txtCPF.Text, 9, 4) + "-" + Right(txtCPF.Text, 2)
                           End If
                        End If
                    End If
        End Select

        If Not Flag Then
           Select Case aField
                  Case "CPF": txtCPF.SetFocus
           End Select
        End If
        FCliente = Flag
End Function

Private Sub TxtProdutoDevolvido_GotFocus()
        With TxtProdutoDevolvido
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        LabelCliente.Caption = NomeCliente
End Sub

Private Sub TxtProdutoDevolvido_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If InStr(1, txtCodigoBarra, "*") > 0 Then
               Qtde = 0
               Qtde = Left(TxtProdutoDevolvido.Text, InStr(1, TxtProdutoDevolvido.Text, "*") - 1)
               TxtProdutoDevolvido.Text = Mid(TxtProdutoDevolvido.Text, InStr(1, TxtProdutoDevolvido.Text, "*") + 1, Len(TxtProdutoDevolvido.Text) - InStr(1, TxtProdutoDevolvido.Text, "*"))
               TxtProdutoDevolvido.Text = Qtde & "*" & TxtProdutoDevolvido.Text
           End If
           Devolucao = True
           SCallProduto TxtProdutoDevolvido.Text
           TxtProdutoDevolvido.Text = vbNullString
           Devolucao = False
        End If
End Sub


