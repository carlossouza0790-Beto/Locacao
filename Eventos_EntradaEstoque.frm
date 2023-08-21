VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form EventosEntradaEstoque 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Entrada de Estoque"
   ClientHeight    =   8340
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   14625
   Icon            =   "Eventos_EntradaEstoque.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8340
   ScaleWidth      =   14625
   Begin VB.Frame FrameFechamento 
      Height          =   8415
      Left            =   0
      TabIndex        =   39
      Top             =   7800
      Visible         =   0   'False
      Width           =   14535
      Begin VB.TextBox TxtCondicaoPagamento 
         Height          =   315
         Left            =   6600
         MaxLength       =   30
         TabIndex        =   40
         Top             =   1800
         Width           =   3735
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridFormaPagamento 
         Height          =   2775
         Left            =   4080
         TabIndex        =   41
         Top             =   2520
         Width           =   6255
         _ExtentX        =   11033
         _ExtentY        =   4895
         _Version        =   393216
         FixedCols       =   0
         ForeColorFixed  =   12582912
         BackColorSel    =   16711680
         ForeColorSel    =   8388608
         Appearance      =   0
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   12
         Left            =   8040
         TabIndex        =   42
         ToolTipText     =   "Sair do Fechamento do Pedido."
         Top             =   5520
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1720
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
         Picture         =   "Eventos_EntradaEstoque.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   11
         Left            =   5520
         TabIndex        =   43
         ToolTipText     =   "Confirma o Fechamento do Pedido"
         Top             =   5520
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1720
         Caption         =   "Confirmar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_EntradaEstoque.frx":0E91
         BackColor       =   14215660
      End
      Begin SimpleCombo.Combo ComboSubGrupo 
         Height          =   315
         Left            =   6600
         TabIndex        =   44
         Top             =   1440
         Width           =   3810
         _ExtentX        =   6720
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
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Condição de Pagamento:"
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
         Index           =   5
         Left            =   3765
         TabIndex        =   49
         Top             =   1800
         Width           =   2715
      End
      Begin VB.Label LabelTotalNota 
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
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   6720
         TabIndex        =   48
         Top             =   1080
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Total da Nota:"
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
         Index           =   4
         Left            =   4335
         TabIndex        =   47
         Top             =   1080
         Width           =   2145
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Fechamento Financeiro da Compra"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   720
         Index           =   22
         Left            =   3360
         TabIndex        =   46
         Top             =   240
         Width           =   7125
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SubGrupo:"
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
         Left            =   5355
         TabIndex        =   45
         Top             =   1440
         Width           =   1125
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   13080
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   27
      Top             =   120
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   28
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
         Picture         =   "Eventos_EntradaEstoque.frx":1070
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   29
         ToolTipText     =   "Ir para o último registro."
         Top             =   0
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
         Picture         =   "Eventos_EntradaEstoque.frx":1248
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   30
         ToolTipText     =   "Pesquisa"
         Top             =   1440
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Pesquisar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_EntradaEstoque.frx":1451
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   31
         ToolTipText     =   "Exclusão da  Entrada no Estoque"
         Top             =   2280
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Excluir      "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_EntradaEstoque.frx":165A
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   32
         ToolTipText     =   "Gravar Entrada no Estoque."
         Top             =   3120
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Gravar     "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_EntradaEstoque.frx":1841
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   33
         ToolTipText     =   "Incluir um nova Entrada no Estoque"
         Top             =   3960
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Novo       "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_EntradaEstoque.frx":19CC
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   34
         ToolTipText     =   "Ir para o primeiro registro."
         Top             =   0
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
         Picture         =   "Eventos_EntradaEstoque.frx":1B66
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   35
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
         Picture         =   "Eventos_EntradaEstoque.frx":1D72
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   36
         ToolTipText     =   "Sair do Modulo de entradas"
         Top             =   4800
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Sair          "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_EntradaEstoque.frx":1F4C
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameEstoque 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808000&
      Height          =   7575
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12975
      Begin VB.TextBox TxtPeca 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   120
         MaxLength       =   20
         TabIndex        =   38
         Top             =   2640
         Width           =   1575
      End
      Begin VB.TextBox TxtOutrasDespesas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   7560
         MaxLength       =   12
         TabIndex        =   25
         ToolTipText     =   "Informe o Valor de Outras Despesas Da Nota."
         Top             =   1920
         Width           =   1785
      End
      Begin VB.TextBox txtTotalNota 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   345
         Left            =   11400
         MaxLength       =   12
         TabIndex        =   23
         Tag             =   "C"
         ToolTipText     =   "Total da Nota "
         Top             =   7080
         Width           =   1455
      End
      Begin VB.TextBox TxtNotaFiscal 
         Height          =   315
         Left            =   2160
         MaxLength       =   10
         TabIndex        =   21
         Top             =   1920
         Width           =   1335
      End
      Begin VB.TextBox TxtUnitario 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   10440
         TabIndex        =   17
         Top             =   2640
         Width           =   975
      End
      Begin VB.TextBox TxtTotal 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   11520
         TabIndex        =   16
         Top             =   2640
         Width           =   1215
      End
      Begin VB.TextBox TxtIDEstoqueEntrada 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   2160
         MaxLength       =   12
         TabIndex        =   6
         Top             =   480
         Width           =   1455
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
         Left            =   4680
         MaxLength       =   20
         TabIndex        =   5
         Top             =   480
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox TxtObservacao 
         Height          =   315
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   4
         Top             =   1440
         Width           =   7215
      End
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Height          =   300
         Index           =   1
         Left            =   1680
         Picture         =   "Eventos_EntradaEstoque.frx":2140
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "F3 - Consulta Produtos "
         Top             =   2640
         Width           =   375
      End
      Begin VB.TextBox TxtQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9600
         MaxLength       =   12
         TabIndex        =   2
         Top             =   2640
         Width           =   735
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   315
         Left            =   2040
         TabIndex        =   1
         Top             =   2640
         Width           =   7455
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridEstoque 
         Height          =   3975
         Left            =   120
         TabIndex        =   7
         Top             =   3000
         Width           =   12660
         _ExtentX        =   22331
         _ExtentY        =   7011
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   12582912
         ForeColorFixed  =   16711680
         BackColorSel    =   16777215
         FocusRect       =   2
         AllowUserResizing=   1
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
      Begin rdActiveDate.ActiveDate actData 
         Height          =   315
         Left            =   7680
         TabIndex        =   8
         Top             =   480
         Width           =   1665
         _ExtentX        =   2937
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
      Begin SimpleCombo.Combo ComFornecedor 
         Height          =   315
         Left            =   2160
         TabIndex        =   14
         Top             =   960
         Width           =   7215
         _ExtentX        =   12726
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
      Begin mccommandv102.mcroundbutton mcroundbuttonOperacao 
         Height          =   315
         Index           =   0
         Left            =   9480
         TabIndex        =   50
         ToolTipText     =   "Relatórios"
         Top             =   960
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         Caption         =   "&Cadastrar"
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
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Outras Despesas:"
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
         Index           =   11
         Left            =   5760
         TabIndex        =   26
         Top             =   1920
         Width           =   1755
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Total da Nota "
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   5
         Left            =   9840
         TabIndex        =   24
         Top             =   7200
         Width           =   1500
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Nota Fiscal:"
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
         Index           =   5
         Left            =   840
         TabIndex        =   22
         Top             =   1920
         Width           =   1185
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Qtde."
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
         Index           =   3
         Left            =   9600
         TabIndex        =   20
         Top             =   2400
         Width           =   570
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Unitário"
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
         Index           =   2
         Left            =   10440
         TabIndex        =   19
         Top             =   2400
         Width           =   825
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Total"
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
         Index           =   8
         Left            =   11520
         TabIndex        =   18
         Top             =   2400
         Width           =   555
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Fornecedor:"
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
         Index           =   1
         Left            =   825
         TabIndex        =   15
         Top             =   960
         Width           =   1200
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Data:"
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
         Index           =   10
         Left            =   7080
         TabIndex        =   13
         Top             =   480
         Width           =   555
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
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
         Left            =   1275
         TabIndex        =   12
         Top             =   480
         Width           =   750
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Observação:"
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
         Left            =   765
         TabIndex        =   11
         Top             =   1440
         Width           =   1260
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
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
         Index           =   6
         Left            =   2040
         TabIndex        =   10
         Top             =   2400
         Width           =   1080
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Peça"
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
         Index           =   7
         Left            =   120
         TabIndex        =   9
         Top             =   2400
         Width           =   540
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   12480
      TabIndex        =   37
      Top             =   7800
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
      Picture         =   "Eventos_EntradaEstoque.frx":33B2
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "Eventos_EntradaEstoque.frx":359B
      Top             =   7920
      Width           =   5700
   End
End
Attribute VB_Name = "EventosEntradaEstoque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstPecas As New ADODB.Recordset
Dim rstMovimentacao As New ADODB.Recordset
Dim rstMovimentacaoItens As New ADODB.Recordset
Dim SqlViewPeças As String
Dim sqlViewMovimentacao, SqlDados  As String
Dim sqlViewMovimentacaoItens As String
Dim aDiaFatura() As Integer
Dim lSave As Boolean
Dim FlagEstoque As Boolean
Dim CountLine As Integer
Dim WhereIm As Boolean
Dim axSaidasAjustes As Integer
Dim IDPeca As Integer
Dim axIDmovimentacao As Long


Private Sub LockButton(argFlag)
        mcroundbuttonMenu(6).Enabled = argFlag
        mcroundbuttonMenu(7).Enabled = argFlag
End Sub
Private Sub SToKeyPressConsulta()
     With ToolsSensitiveSearchCadastros
           .PassVarWhoField = "Peças"
           .PassVarWhoForm = Me.Name
           .Show
        End With
        S_EndOFMessage
End Sub

Private Sub SCombos()

     S_Message "Carregando Fornecedores..."
                  Dim rstFornecedores As New ADODB.Recordset
                  Dim cmdFornecedores As New ADODB.Command
                  Dim CountRegister As Long
                  
                  Set cmdFornecedores.ActiveConnection = CnnConexao
                      cmdFornecedores.CommandText = "Pesquisa_Fornecedores"
                  Set rstFornecedores = cmdFornecedores.Execute(, , adCmdStoredProc)
                  
                  With rstFornecedores
                       If .RecordCount > 0 Then
                          .MoveFirst
                          ComFornecedor.Clear
                          ComFornecedor.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstFornecedores = Nothing
                       Set cmdFornecedores = Nothing
                  End With
       S_Message "Carregando SubGrupos..."
'                  Dim rstComboSubGrupo As New ADODB.Recordset
'                  Dim cmdComboSubGrupo As New ADODB.Command
'
'                  Set cmdComboSubGrupo.ActiveConnection = CnnConexao
'                      cmdComboSubGrupo.CommandText = "SP_Cadastro_SubGrupo_Despesas"
'                  Set rstComboSubGrupo = cmdComboSubGrupo.Execute(, , adCmdStoredProc)
'                  With rstComboSubGrupo
'                       If .RecordCount > 0 Then
'                           .MoveFirst
'                           ComboSubGrupo.Clear
'                           ComboSubGrupo.DataArray = .GetRows(.RecordCount)
'                       End If
'                       .Close
'                       Set cmdComboSubGrupo = Nothing
'                       Set rstComboSubGrupo = Nothing
'                  End With
         S_EndOFMessage
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstMovimentacao, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstMovimentacao, MOVE_NEXT, Me) Then SToLoad
End Sub
               
Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstMovimentacao, MOVE_PREVIOUS, Me) Then SToLoad
End Sub
               
Private Sub SToFirstRegister()
        If F_NavigateRegister(rstMovimentacao, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstMovimentacao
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

Private Sub SToSearch()
      With ToolsSensitiveSearchCadastros
         If WhereIm Then
             .PassVarWhoField = "Peças"
             .PassVarWhoForm = Me.Name
         Else
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .PassVarWhoSql = "SPReturn_EntradaEstoque"
         End If
         .Show
      End With
      S_EndOFMessage
End Sub

Private Sub SToSearchNumber()
          Dim Busca As String
          
          Let Busca = InputBox("Informe o número da Entrada.", "Busca pelo número da Entrada.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              With rstMovimentacao
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "ID_Movimento=" & Busca
                     If Not .EOF Then
                        SToLoad
                     Else
                         S_ErroBox "Nenhum Lançamento de Entrada foi encontrado com o número informado.", _
                                   "Refaça a busca ou chame o relatório e verifique se existe.", _
                                   "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                       "O que foi informado não é Entrada de Estoque.", _
                       "Busca cancelada..."
         End If
         
        S_EndOFMessage
End Sub


Private Sub SToExclude()
        Dim rstExclueItens As New ADODB.Recordset
        Dim SqlViewExclueItens As String

        If Trim(TxtIDEstoqueEntrada.Text) = vbNullString Then
           S_ErroBox "Sem Entrada ativa...", _
                     "Para poder excluir é necessário que a Entrada esteja ativa em tela.", _
                     "Exclusão cancelada..."
           GoTo GoSToExclude
        End If

        If MsgBox("Deseja realmente Excluir esta Entrada ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

        S_Message "Excluindo registro..."
                   With rstMovimentacao
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_Movimento=" & TxtIDEstoqueEntrada.Text
                        If Not .EOF Then
                          !FlagExclusao = True
                          !LoginExclusao = "teste"
                          !DataExclusao = Date
                          !HoraExclusao = time
                          .Update
                          .Requery
                        End If

                        'Exclui os itens e removimenta o estoque
                        Let SqlViewExclueItens = "Select * From Eventos_MovimentacaoItens " & _
                                                 "Where Eventos_MovimentacaoItens.FlagExclusao=False " & _
                                                 "And Eventos_MovimentacaoItens.ID_Movimento=" & TxtIDEstoqueEntrada.Text
                        rstExclueItens.Open SqlViewExclueItens, CnnConexao, adOpenKeyset, adCmdTable
                        With rstExclueItens
                             If .RecordCount > 0 Then
                                Do While Not .EOF
                                        CnnConexao.Execute "Update Cadastro_Peças " & _
                                                           "Set EstoqueEntrada = EstoqueEntrada - " & !quantidade & _
                                                           " where ID_Peça = " & !ID_Produto
                                         !FlagExclusao = True
                                         !LoginExclusao = pUsuarioLogado
                                         !DataExclusao = Date
                                         !HoraExclusao = time
                                         .Update
                                         .MoveNext
                                Loop
                                .Requery
                             End If
                        End With
                   End With
        SToNew
        MsgBox "Exclusão feita com sucesso...", vbOKOnly, "Exclusão do Movimento"

GoSToExclude:
        S_EndOFMessage
End Sub


Private Sub SLastLine(aGrade As MSHFlexGrid)
        Let CountLine = 0
        aGrade.SetFocus
 
        Let CountLine = 0
        For CountLine = 1 To aGrade.Cols - 1
            SendKeys "{LEFT}", True
        Next
        aGrade.Col = 1
End Sub

Private Function F_BuscaNasGrades(argCodigo As String)
        Dim LinhaAtualGrade As Integer
        Dim LinhaAtual As Integer
        Dim ColunaAtual As Integer
        Dim pContadorLoop As Integer

        With MSHFlexGridEstoque
               Let LinhaAtual = .Row
               Let ColunaAtual = .Col

               If LinhaAtual > 1 Then
                  Let LinhaAtualGrade = 1
                  .Col = 1
                  Let pContadorLoop = 0
                  For pContadorLoop = LinhaAtualGrade To .Rows - LinhaAtual
                       .Row = pContadorLoop
                       If .Text = argCodigo Then F_BuscaNasGrades = .Row: Exit Function
                  Next
                  F_BuscaNasGrades = 0
               End If

               Let .Row = LinhaAtual
               Let .Col = ColunaAtual
        End With
End Function

Private Sub SMarcarCelularAtiva(Coluna As Integer, Linha As Integer, Grade As MSHFlexGrid)
        Dim Forloop As Integer
        Dim SimNao As Boolean
        Dim CorAUsar
        Let SimNao = True

        Let CorAUsar = IIf(F_EImpar(Linha), &HE0E0E0, &H80000005)
        For Forloop = 0 To Grade.Cols - 1
            Grade.Col = Forloop
            Grade.CellBackColor = CorAUsar
        Next
        Grade.Col = Coluna: Grade.CellBackColor = RGB(255, 255, 0)
End Sub

Private Sub SGradeTitulo()
        S_Message "Cria o cabecalho..."
                    With MSHFlexGridEstoque
                           .Clear: .Rows = 2: .Cols = 8: .Row = 0
                           .Col = 0: .Text = "ID": .ColWidth(0) = 0
                           .Col = 1: .Text = "Peça": .ColWidth(1) = 2050
                           .Col = 2: .Text = "Descrição": .ColWidth(2) = 7140
                           .Col = 3: .Text = "Quant": .ColWidth(3) = 1000
                           .Col = 4: .Text = "Unitario": .ColWidth(4) = 1200
                           .Col = 5: .Text = "Total": .ColWidth(5) = 1200
                           .Col = 6: .ColWidth(6) = 0
                           .Col = 7: .ColWidth(7) = 0

                           .Row = 1: .Col = 2
                     End With

        S_EndOFMessage
End Sub

Private Sub SToReport()

End Sub

Private Sub SToLoad()
         Dim rstItens As New ADODB.Recordset
         Dim i As Integer

         On Error GoTo GoSToLoad
         SToNew

         If rstMovimentacao.RecordCount = 0 Then GoTo GoSToLoad

         TxtIDEstoqueEntrada.Text = F_Zero(rstMovimentacao!ID_Movimento, 5)
         If Not IsNull(rstMovimentacao!data) Then actData.Text = rstMovimentacao!data
         If Not IsNull(rstMovimentacao!Observacao) Then txtObservacao.Text = rstMovimentacao!Observacao
         If Not IsNull(rstMovimentacao!Nota) Then TxtNotaFiscal.Text = rstMovimentacao!Nota
         If Not IsNull(rstMovimentacao!ValorDespesas) Then TxtOutrasDespesas.Text = Format(rstMovimentacao!ValorDespesas, cMaskCurrency)

         ComFornecedor.id = rstMovimentacao!ID_Fornecedor
         
         Let SqlView = "Select * from Eventos_MovimentacaoItens where Eventos_MovimentacaoItens.Id_Movimento = " & TxtIDEstoqueEntrada.Text & " and Eventos_MovimentacaoItens.FlagExclusao = False and Eventos_MovimentacaoItens.Tipo = 'E'"
         rstItens.Open SqlView, CnnConexao, adOpenKeyset, adCmdTable
         If rstItens.RecordCount = 0 Then GoTo GoSToLoad

         rstItens.MoveLast
         rstItens.MoveFirst
         For i = 0 To rstItens.RecordCount - 1
                MSHFlexGridEstoque.Row = MSHFlexGridEstoque.Rows - 1
                MSHFlexGridEstoque.Col = 0: MSHFlexGridEstoque.Text = rstItens!ID_Produto
                MSHFlexGridEstoque.Col = 1: MSHFlexGridEstoque.Text = FDescricaoItem(rstItens!ID_Produto, False)
                MSHFlexGridEstoque.Col = 2: MSHFlexGridEstoque.Text = FDescricaoItem(rstItens!ID_Produto, True)
                MSHFlexGridEstoque.Col = 3: MSHFlexGridEstoque.Text = IIf(IsNull(rstItens!quantidade), 0, rstItens!quantidade)
                MSHFlexGridEstoque.Col = 4: MSHFlexGridEstoque.Text = Format(IIf(IsNull(rstItens!Unitario), 0, rstItens!Unitario), cMaskCurrency)
                MSHFlexGridEstoque.Col = 5: MSHFlexGridEstoque.Text = Format(IIf(IsNull(rstItens!Unitario * rstItens!quantidade), 0, rstItens!Unitario * rstItens!quantidade), cMaskCurrency)
                MSHFlexGridEstoque.Col = 6: MSHFlexGridEstoque.Text = rstItens!Id_MovimentoItem
                rstItens.MoveNext
                MSHFlexGridEstoque.AddItem vbNullString
          Next
          SSomaItens

GoSToLoad:
         S_EndOFMessage
End Sub

Private Sub SToSave()
          Dim CountLine As Integer
          Dim axIDmovimentacao As Long
          Dim rstEntradas As New ADODB.Recordset
          Dim cmdEntradas As New ADODB.Command
          Dim AxIDProduto As Long
          Dim AxEntradas As Integer
          Dim AxSaidas As Integer
          If TxtIDEstoqueEntrada.Text <> "" Then
                    S_ErroBox "Entrada de Peças não pode ser alterado. Já gerou lançamento no Financeiro", _
                              "Caso precise corrigir o estoque, faça um Ajuste de Estoque.", _
                              "Validação de Campo..."
                    Exit Sub
          
          End If
          If actData.Text = "" Then
                    S_ErroBox "Data de Entrada não informada.", _
                              "Informe a Data de Entrada das Peças.", _
                              "Validação de Campo..."
                 Exit Sub
          End If
          If ComFornecedor.id = 0 Then
                    S_ErroBox "Fornecedor não informado.", _
                              "Informe o Fornecedor das Peças.", _
                              "Validação de Campo..."
                 Exit Sub
          End If
          
          'não há itens lancados na grid
          MSHFlexGridEstoque.Row = 1
          MSHFlexGridEstoque.Col = 0
          If MSHFlexGridEstoque.Text = vbNullString Then GoTo GoSToSave

          If MsgBox("Deseja Realmente atualizar o Estoque?", _
                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                       "Pedido de Gravação...") = vbNo Then GoTo GoSToSave

          LabelTotalNota.Caption = txtTotalNota.Text
          'SToFechamentoFinanceiro
           S_Message "Gravando Cabeça"
                 With rstMovimentacao
                      If TxtIDEstoqueEntrada.Text = vbNullString Then   'inclusao
                          .AddNew
                      End If
                      !ID_Empresa = EmpresaID
                      !data = actData.Text
                      !ID_Fornecedor = ComFornecedor.id
                      !Nome_Fornecedor = ComFornecedor.Text
                      !Nota = TxtNotaFiscal.Text
                      !Tipo = "E"
                      !Observacao = txtObservacao.Text
                      .Update
                      'rstMovimentacao.Requery
                      
                      axIDmovimentacao = !ID_Movimento
                End With
          S_Message "Gravando"
                        Dim QuantAnterior As Integer
                        With MSHFlexGridEstoque
                               For CountLine = 1 To .Rows - 1
                                   Let QuantAnterior = 0

                                    'procura o equipamento
                                    .Row = CountLine
                                    .Col = 0
                                    If Trim(.Text) <> vbNullString Then
                                           'movimentação de itens
                                           If TxtIDEstoqueEntrada.Text = vbNullString Then   'inclusao
                                               rstMovimentacaoItens.AddNew
                                           Else
                                              'alteração
                                              .Col = 3: QuantAnterior = CDbl(.Text)
                                              .Col = 6
                                               If rstMovimentacaoItens.RecordCount > 0 Then rstMovimentacaoItens.MoveFirst
                                               rstMovimentacaoItens.Find "ID_MovimentoItem=" & .Text
                                               If rstMovimentacaoItens.EOF Then
                                                   rstMovimentacaoItens.AddNew
                                               End If
                                           End If
                                           rstMovimentacaoItens!ID_Movimento = axIDmovimentacao
                                           rstMovimentacaoItens!data = actData.Text
                                           .Col = 0
                                           rstMovimentacaoItens!ID_Produto = .Text
                                           .Col = 3
                                           rstMovimentacaoItens!quantidade = CDbl(.Text)   ' + (CDbl(.Text) - QuantAnterior)
                                           .Col = 4
                                           rstMovimentacaoItens!Unitario = CDbl(.Text)
                                           rstMovimentacaoItens!ID_Fornecedor = ComFornecedor.id
                                           rstMovimentacaoItens!Tipo = "E"
                                           If Not IsNull(rstMovimentacaoItens!DataCadastro) Then rstMovimentacaoItens!DataCadastro = Date
                                           rstMovimentacaoItens.Update

                                           'Atualiza o estoque pela movimentação
                       
                                           .Col = 0
                                           AxIDProduto = .Text
                    
                                           Set cmdEntradas.ActiveConnection = CnnConexao
                                               cmdEntradas.CommandText = "SPReturn_PecaEntradas"
                                           Set rstEntradas = cmdEntradas.Execute(, AxIDProduto, adCmdStoredProc)
                                           AxEntradas = 0
                                           With rstEntradas
                                                 If .RecordCount > 0 Then
                                                   .MoveLast: .MoveFirst
                                                   AxEntradas = IIf(Not IsNull(!Entradas), !Entradas, 0)
                                                 End If
                                                 .Close
                                           End With
                                
                                           Dim rstSaidas As New ADODB.Recordset
                                           Dim cmdSaidas As New ADODB.Command
                                
                                           Set cmdSaidas.ActiveConnection = CnnConexao
                                               cmdSaidas.CommandText = "SPReturn_PecaSaidas"
                                           Set rstSaidas = cmdSaidas.Execute(, AxIDProduto, adCmdStoredProc)
                                           AxSaidas = 0
                                           With rstSaidas
                                                If .RecordCount > 0 Then
                                                   .MoveLast: .MoveFirst
                                                   AxSaidas = IIf(Not IsNull(!Saidas), !Saidas, 0)
                                                 End If
                                                .Close
                                           End With
                                           
                                           'Saidas por Ajuste
                                           Dim rstSaidasAjuste As New ADODB.Recordset
                                           Dim cmdSaidasAjuste As New ADODB.Command
                                
                                           Set cmdSaidasAjuste.ActiveConnection = CnnConexao
                                               cmdSaidasAjuste.CommandText = "SPReturn_PecaSaidasAjustes"
                                           Set rstSaidasAjuste = cmdSaidasAjuste.Execute(, AxIDProduto, adCmdStoredProc)
                                           With rstSaidasAjuste
                                                If .RecordCount > 0 Then
                                                   .MoveLast: .MoveFirst
                                                   AxSaidas = AxSaidas + IIf(Not IsNull(!SaidasAjustes), !SaidasAjustes, 0)
                                                 End If
                                                .Close
                                           End With
                                           
                                           CnnConexao.Execute "Update Cadastro_Peças " & _
                                                          "Set EstoqueEntrada = " & AxEntradas & _
                                                          ", EstoqueSaida = " & AxSaidas & _
                                                          " Where ID_Peça =" & AxIDProduto
                    
                                 End If
                                 Next
                       End With
                       LockButton True
                      
                       MsgBox "Atualização de estoque concluido...", vbExclamation, "Atualização com sucesso.                 "

                       SToNew

GoSToSave:
             S_EndOFMessage
End Sub
Private Sub StoSaveFinanceiro()
          On Error GoTo errStoSave
          
          Dim CountLine As Integer
          Dim axIDmovimentacao As Long
          Dim AxEntradas As Double
          Dim AxSaidas As Double
          Dim AxObservacao As String
          S_Message "Gravando Cabeça"
                 With rstMovimentacao
                      If TxtIDEstoqueEntrada.Text = vbNullString Then   'inclusao
                          .AddNew
                      End If
                      !ID_Empresa = EmpresaID
                      !data = actData.Text
                      !ID_Fornecedor = ComFornecedor.id
                      !Tipo = "E"
                      !Observacao = IIf(IsNull(txtObservacao.Text), Null, txtObservacao.Text)
                      !ValorDespesas = IIf(IsNull(TxtOutrasDespesas.Text), 0, TxtOutrasDespesas.Text)
                      !Nota = IIf(IsNull(TxtNotaFiscal.Text), Null, TxtNotaFiscal.Text)
                      !DataCadastro = Date
                      .Update
                      axIDmovimentacao = !ID_Movimento
                End With
                
                'deleta a movimentação, se existir
                CnnConexao.Execute "Delete * from Eventos_MovimentacaoItens  " & _
                                   " where ID_Movimento = " & axIDmovimentacao
                                   
          S_Message "Gravando Movimentação dos Peças"
                        Dim QuantAnterior As Integer
                        With MSHFlexGridEstoque
                               For CountLine = 1 To .Rows - 1
                                    Let QuantAnterior = 0
                                    .Row = CountLine
                                    .Col = 0
                                    If Trim(.Text) <> vbNullString Then
                                           rstMovimentacaoItens.AddNew
                                           rstMovimentacaoItens!ID_Movimento = axIDmovimentacao
                                           rstMovimentacaoItens!data = actData.Text
                                           rstMovimentacaoItens!ID_Produto = .TextMatrix(.Row, 0)
                                           rstMovimentacaoItens!quantidade = CDbl(.TextMatrix(.Row, 3))
                                           rstMovimentacaoItens!Unitario = CDbl(.TextMatrix(.Row, 4))
                                           rstMovimentacaoItens!ID_Fornecedor = ComFornecedor.id
                                           rstMovimentacaoItens!Tipo = "E"
                                           If Not IsNull(rstMovimentacaoItens!DataCadastro) Then rstMovimentacaoItens!DataCadastro = Date
                                           rstMovimentacaoItens.Update

                                           'Peças
                                           .Col = 0
                                           
                                            'Atualiza o Estoque pela Movimentação
                                           Dim rstEntradas As New ADODB.Recordset
                                           Dim cmdEntradas As New ADODB.Command
                                    
                                           Set cmdEntradas.ActiveConnection = CnnConexao
                                               cmdEntradas.CommandText = "SPReturn_PecaEntradas"
                                           Set rstEntradas = cmdEntradas.Execute(, .TextMatrix(.Row, 0), adCmdStoredProc)
                                           AxEntradas = 0
                                           With rstEntradas
                                                    If .RecordCount > 0 Then
                                                      .MoveLast: .MoveFirst
                                                      AxEntradas = IIf(Not IsNull(!Entrada), !Entrada, 0)
                                                    End If
                                                    .Close
                                           End With
                                          
                                           Dim rstSaidas As New ADODB.Recordset
                                           Dim cmdSaidas As New ADODB.Command
                          
                                           Set cmdSaidas.ActiveConnection = CnnConexao
                                               cmdSaidas.CommandText = "SPReturn_PecaSaidas"
                                           Set rstSaidas = cmdSaidas.Execute(, .TextMatrix(.Row, 0), adCmdStoredProc)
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
                                           Set rstSaidas = cmdSaidas.Execute(, .TextMatrix(.Row, 0), adCmdStoredProc)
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
                                                              ", PrecoUltimaCompra = " & Replace(Replace(.TextMatrix(.Row, 4), ".", ""), ",", ".") & _
                                                              ", DataUltimaCompra = '" & actData.Text & "'" & _
                                                              ", ID_UltimoFornecedor = " & ComFornecedor.id & _
                                                              " Where Cadastro_Peças.ID_Peça = " & .TextMatrix(.Row, 0)
                                                              
                                                
                                             
                                    End If
                               Next
                End With
               'Delete a movimentação no Financeiro
                If Val(axIDmovimentacao) > 0 Then
                    CnnConexao.Execute "Update Financeiro_Financas " & _
                                       "Set Financeiro_Financas.FlagExclusao=True " & _
                                       ", Financeiro_Financas.LoginExclusao= '" & pUsuarioLogado & "'" & _
                                       ", Financeiro_Financas.DataExclusao=" & Date & _
                                       ", Financeiro_Financas.HoraExclusao=#" & Format(Now, "Long Time") & _
                                       "# Where Financeiro_Financas.ID_Entrada=" & axIDmovimentacao
                End If
                Rem *** INCLUINDO NO FINANCEIRO **************************
        S_Message "Gravando os detalhes da Requisicao"
              Dim CountDetalhes As Integer
              For CountDetalhes = 1 To MSHFlexGridFormaPagamento.Rows - 1
                         If Trim(MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
                            If txtObservacao.Text = "" Then
                                AxObservacao = "."
                            Else
                                AxObservacao = txtObservacao.Text
                            End If
'                            CnnConexao.Execute "Insert into Financeiro_Financas (ID_Empresa, DataCadastro, ID_Estabelecimento, ID_TipoDocumento, Documento, NotaFiscal, Tipo, ID_SubGrupo, Valor, DataVencimento, DataPrevisao, Objeto, FlagOperacao) " & _
'                                                                   "Values " & _
'                                                                   "(" & EmpresaID & ", " & actData.Text & ", " & ComFornecedor.id & ", 9, " & IIf(IsNull(txtNotaFiscal.Text), Null, txtNotaFiscal.Text) & "','" & IIf(IsNull(txtNotaFiscal.Text), Null, txtNotaFiscal.Text) & _
'                                                                     "',  'AD',  " & ComboSubGrupo.id & "," & CDbl(MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 1)) & ", '" & MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 2) & "', '" & _
'                                                                     MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 2) & "', '" & axObservacao & "', 0 " & ")"
                            
                            SqlView = "Insert into Financeiro_Financas (ID_Empresa, DataCadastro, ID_Estabelecimento, ID_TipoDocumento, Documento, NotaFiscal, Tipo, ID_SubGrupo, Valor, DataVencimento, DataPrevisao, Objeto, FlagOperacao) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", '" & actData.Text & "', " & ComFornecedor.id & ", 9, '" & IIf(IsNull(TxtNotaFiscal.Text), Null, TxtNotaFiscal.Text) & "','" & IIf(IsNull(TxtNotaFiscal.Text), Null, TxtNotaFiscal.Text) & _
                                                                     "',  'AD',  " & ComboSubGrupo.id & "," & CDbl(MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 1)) & ", '" & MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 2) & "', '" & _
                                                                     MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 2) & "', '" & AxObservacao & "', " & False & ")"
                             CnnConexao.Execute SqlView
                        End If
              Next
              MsgBox "Atualização de estoque concluido...", vbExclamation, "Atualização com sucesso.                 "
              SToNew
              Exit Sub
errStoSave:
            MsgBox "Problemas na gravação do lançamento...", vbOKOnly, "Consistencia de Dados."
            S_EndOFMessage
End Sub
Private Sub SToFechamentoFinanceiro()
          FrameFechamento.Visible = True
          FrameFechamento.Top = 120
          ComboSubGrupo.SetFocus
          SHeaderFormaPagamento 2
End Sub


Private Sub SToNew()
        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        S_ShotCutKeyBaseboard rstMovimentacao.AbsolutePosition, rstMovimentacao.RecordCount, Me
        'LockButton False
        TxtOutrasDespesas.Text = "0,00"
        txtTotalNota.Text = "0,00"
        ComFornecedor.id = -1
        SGradeTitulo
        actData.Text = Date
        actData.SetFocus
        
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub actData_GotFocus()
        actData.SelLength = Len(actData.Text)
        actData.BackColor = IniColorGoFocus
        WhereIm = False
End Sub

Private Sub actData_KeyPress(KeyAscii As Integer)
        On Error GoTo errGoToData
        If KeyAscii = vbKeyReturn Then ComFornecedor.SetFocus
errGoToData:
        S_EndOFMessage
End Sub

Private Sub actData_LostFocus()
        actData.BackColor = IniColorLostFocus
End Sub


Private Sub butTable_Click(Index As Integer)
        With ToolsSensitiveSearchCadastros
           .PassVarWhoField = "Peças"
           .PassVarWhoForm = Me.Name
           .Show
        End With
        S_EndOFMessage
End Sub

Private Sub ComboSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtCondicaoPagamento.SetFocus
End Sub

Private Sub ComFornecedor_GotFocus()
        WhereIm = False
End Sub

Private Sub ComFornecedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObservacao.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
                Select Case KeyCode
               Case vbKeyF3: SToKeyPressConsulta
               Case vbKeyF4:  SToReport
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
        On Error GoTo errEntradaPeças
        
    S_Message "Janela da Eventos - Entrada de Estoque"
                  Let VersaoWin = "V1.0.0.0 - "
                  S_CenterFormsSon HBSLoc, Me, 800
                  S_BackColor Me
                  Me.Caption = VersaoWin
                  Me.Top = 60
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  FlagEstoque = F_ResearchTables("Cadastro_Peças")
        
                  If Not FlagEstoque Then
                       S_ErroBox "Tabela não existe...", _
                                 "A tabela Peças não existe no banco de dados atual...", _
                                 "Verificação de Tabelas..."
                       Exit Sub
                  End If

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlViewPeças = "Select * From  Cadastro_Peças " & _
                                      "Where ((Cadastro_Peças.FlagExclusao)=False) "
                                          
                  Let sqlViewMovimentacao = "Select * From Eventos_Movimentacao " & _
                                            "Where Eventos_Movimentacao.FlagExclusao =False " & _
                                            "and Tipo = 'E'  and AjusteEstoque = false " & _
                                            "Order By Eventos_Movimentacao.ID_Movimento"
                                              
                  Let sqlViewMovimentacaoItens = "Select * From  Eventos_MovimentacaoItens " & _
                                                 "Where ((Eventos_MovimentacaoItens.FlagExclusao)=False)"

        S_Message "Abrindo tabela de Peças..."
                  rstPecas.Open SqlViewPeças, CnnConexao, adOpenKeyset, adCmdTable
                  rstMovimentacao.Open sqlViewMovimentacao, CnnConexao, adOpenKeyset, adCmdTable
                  rstMovimentacaoItens.Open sqlViewMovimentacaoItens, CnnConexao, adOpenKeyset, adCmdTable

        S_Message "Configuração local..."
                        S_ShotCutKeyBaseboard rstMovimentacao.AbsolutePosition, rstMovimentacao.RecordCount, Me
       S_Message "Titulos da Grade"
                        SGradeTitulo
                        SCombos
                        SToNew
                        actData.Text = Date
                        actData.SetFocus
errEntradaPeças:
       S_EndOFMessage
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error Resume Next
           rstPecas.Close
           Set rstPecas = Nothing
           rstMovimentacao.Close
           Set rstPecas = Nothing
           rstMovimentacaoItens.Close
           Set rstMovimentacaoItens = Nothing
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
               Case 12
                        FrameFechamento.Visible = False
                        MsgBox "Lançamento não gravado. Operador cancelou operação", vbOKOnly, "Operação Cancelada"
                        actData.SetFocus
               Case 11: FrameFechamento.Visible = False: StoSaveFinanceiro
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
End Sub

Private Sub mcroundbuttonOperacao_Click(Index As Integer)
        Dim CadastrarEstabelecimento As String
        Dim rstCadastro As New ADODB.Recordset
        Dim IDAdicao As Integer
        
        CadastrarEstabelecimento = InputBox("Informe o nome do Fornecedor que deseja Adicionar. " & vbCrLf & vbCrLf & _
                                            "Obs.: Para complementar os dados do Fornecedor adicionado, vá ao Cadastro de Fornecedores" & ".", _
                                            "Adição Rápida de Fornecedores")
        If CadastrarEstabelecimento = "" Then Exit Sub
        rstCadastro.Open "Select * From Cadastro_fornecedor Where ((Cadastro_fornecedor.FlagExclusao)=False)", CnnConexao, adOpenKeyset, adCmdTable
        With rstCadastro
              .AddNew
              !Nome = UCase(CadastrarEstabelecimento)
              !Fantasia = UCase(CadastrarEstabelecimento)
              .Update
              Let IDAdicao = !ID_Fornecedor
        End With
        rstCadastro.Close
        Set rstCadastro = Nothing
        
        SCombos
        ComFornecedor.id = IDAdicao
        ComFornecedor.SetFocus
End Sub

Private Sub MSHFlexGridEstoque_Click()
          SMarcarCelularAtiva MSHFlexGridEstoque.Col, MSHFlexGridEstoque.Row, MSHFlexGridEstoque
End Sub

Private Sub MSHFlexGridEstoque_DblClick()
        Dim QuantidadeAtual As Integer
        Dim IDEquipamento As Integer
        Dim IDItens As Integer
        
        If MSHFlexGridEstoque.Rows - 1 = 1 Then
               S_ErroBox "Você está na última linha", _
                         "Você não poderá excluir a última linha disponivel.", _
                         "Validação da Grade"
               Exit Sub
        End If

        If MsgBox("Deseja Realmente Excluir este Item ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridEstoque

        If Trim(TxtIDEstoqueEntrada.Text) = vbNullString Then
           MSHFlexGridEstoque.RemoveItem MSHFlexGridEstoque.Row
        Else
           With MSHFlexGridEstoque
                .Col = 0: Let IDEquipamento = .Text
                .Col = 4: Let QuantidadeAtual = .Text
                .Col = 5: Let IDItens = IIf(Trim(.Text) = vbNullString, 0, .Text)

                .Col = 5
                If Trim(.Text) <> vbNullString Then
                    CnnConexao.Execute "Update Cadastro_Peças " & _
                                        "Set EstoqueEntrada = EstoqueEntrada - " & QuantidadeAtual & _
                                        " where ID_Peça = " & IDEquipamento

                End If

               .RemoveItem .Row
           End With
        End If
        MSHFlexGridEstoque.Refresh
        SSomaItens
        
GoMSHFlexGridEstoque:
       S_EndOFMessage
End Sub

Private Function fConsistencia(argFields As String)
        Dim Flag As Boolean
        Let Flag = True
        Select Case argFields
               Case "Data"
                    If actData.Text = vbNullString Then
                       S_ErroBox "Não foi informado a data da Nota Fiscal.", _
                                 "É necessário informar a data da Nota Fiscal.", _
                                 "Validação de dados."
                       Flag = False
                    End If
               Case "Fornecedor"
                    If ComFornecedor.id = 0 Then
                       S_ErroBox "Fornecedor não informado.", _
                                 "Informe o Fornecedor.", _
                                 "Validação de dados."
                       Let Flag = False
                    End If
               Case "Grupo"
                    If ComboSubGrupo.id = 0 Then
                       S_ErroBox "Grupo não informado.", _
                                 "Informe o Grupo Financeiro.", _
                                 "Validação de dados."
                       Let Flag = False
                    End If
                Case "CondicaoPagamento"
                    If TxtCondicaoPagamento.Text = vbNullString Then
                       S_ErroBox "Não foi informado a Condição de Pagamento.", _
                                 "Informe a condição de pagamento que deseja utilizar.", _
                                 "Validação de Campos"
                       Flag = False
                End If
        End Select
        
        If Not Flag Then
            Select Case argFields
                   Case "Data": actData.SetFocus
                   Case "Fornecedor": ComFornecedor.SetFocus
                   Case "CondicaoPagamento": TxtCondicaoPagamento.SetFocus
            End Select
        End If
        fConsistencia = Flag
End Function

Private Function FDescricaoItem(ArgDescricao As Integer, ArgTipo As Boolean) As String
On Error Resume Next
        Dim rstPecas As New ADODB.Recordset
         
        rstPecas.Open "Select ID_Peça, Codigo, Descricao from Cadastro_Peças Where FlagExclusao = False and ID_Peça = " & ArgDescricao, CnnConexao, adOpenKeyset, adCmdTable
        
        If rstPecas.RecordCount = 0 Then FDescricaoItem = "none"
        If ArgTipo Then
           FDescricaoItem = IIf(IsNull(rstPecas!Descricao), "none", rstPecas!Descricao)
        Else
           FDescricaoItem = IIf(IsNull(rstPecas!Codigo), "none", rstPecas!Codigo)
        End If
        rstPecas.Close
        Set rstPecas = Nothing
End Function


Private Sub MSHFlexGridFormaPagamento_Click()
        S_ToMarkActiveCell MSHFlexGridFormaPagamento.Col, MSHFlexGridFormaPagamento.Row, MSHFlexGridFormaPagamento
End Sub

Private Sub MSHFlexGridFormaPagamento_KeyPress(KeyAscii As Integer)
        On Error GoTo errFlexGridFormaPagamento
        Dim ProdAnt As String
        Dim CelulaAnterior As Integer
        Dim Axcont As Integer
        
        With MSHFlexGridFormaPagamento
             Select Case KeyAscii
                    Case vbKeyUp
                         S_ToMarkActiveCell .Col, .Row, MSHFlexGridFormaPagamento
                    Case vbKeyReturn
                         Select Case .Col
                                Case 0 'Parcela
                                        .Col = 1
                                        S_ToMarkActiveCell .Col, .Row, MSHFlexGridFormaPagamento
                                        .SetFocus
                                Case 1 'Valor
                                     If .TextMatrix(.Row, 1) = vbNullString Then
                                        S_ErroBox "Valor não pode ficar em branco.", _
                                                  "Informe um valor valido.", _
                                                  "Validação de dados."
                                        .Col = 1
                                        .SetFocus
                                        Exit Sub
                                     Else
                                        .Text = Format(.Text, cMaskCurrency)
                                        .Col = 2
                                     End If
                                     S_ToMarkActiveCell .Col, .Row, MSHFlexGridFormaPagamento
                                Case 2 'Vencimento
                                     If .TextMatrix(.Row, 2) = vbNullString Then
                                        S_ErroBox "Vencimento ficou vazio.", _
                                                  "Informe um vencimento valido.", _
                                                  "Validação de dados."
                                        .SetFocus
                                     End If
                                     If Not IsDate(.TextMatrix(.Row, 2)) Then
                                        S_ErroBox "Data de Vencimento Invalida.", _
                                                  "Informe um Vencimento Valido.", _
                                                  "Validação de dados."
                                        .SetFocus
                                        Exit Sub
                                     End If
                                     .Row = .Rows - 1
                                     .Col = 1
                                     S_ToMarkActiveCell .Col, .Row, MSHFlexGridFormaPagamento
                                     .SetFocus
 
                                     SLastLine MSHFlexGridFormaPagamento
                              End Select
                         Case vbKeyBack
                              If .Col = 1 Or .Col = 2 Then
                                 If Trim(.Text) <> vbNullString Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridFormaPagamento
                                    .Text = Left(.Text, Len(.Text) - 1)
                                 End If
                              End If
                          Case 44
                               If .Col = 1 Or .Col = 2 Then .Text = .Text + Chr(KeyAscii)
                          Case Else
                               If .Col = 1 Or .Col = 2 Then
                                  .Text = .Text + Chr(KeyAscii)
                               ElseIf .Col = 4 Or .Col = 5 Or .Col = 6 Or .Col = 7 Or .Col = 8 Then
                                      If KeyAscii >= 43 And KeyAscii <= 57 Then
                                         .Text = .Text + Chr(KeyAscii)
                                      End If
                               End If
                   End Select
            End With
            
            Exit Sub

errFlexGridFormaPagamento:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro em alguma celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub
End Sub

Private Sub txtAutomatico_Change()
        If Trim(txtAutomatico.Text) <> vbNullString Then
           With rstMovimentacao
                  If .RecordCount > 0 Then .MoveFirst
                  .Find "ID_Movimento=" & txtAutomatico.Text
                  If Not .EOF Then SToLoad
           End With
        End If
        S_EndOFMessage
End Sub


Private Sub TxtCondicaoPagamento_GotFocus()
        With TxtCondicaoPagamento
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtCondicaoPagamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If fConsistencia("CondicaoPagamento") Then
                   SDesmembramento TxtCondicaoPagamento.Text
                   mcroundbuttonMenu(11).SetFocus
             End If
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub TxtCondicaoPagamento_LostFocus()
        TxtCondicaoPagamento.BackColor = IniColorLostFocus
End Sub


Private Sub TxtIDEstoqueEntrada_GotFocus()
        With TxtIDEstoqueEntrada
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub TxtIDEstoqueEntrada_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            txtAutomatico.Text = TxtIDEstoqueEntrada.Text
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
    
End Sub

Private Sub TxtIDEstoqueEntrada_LostFocus()
        TxtIDEstoqueEntrada.BackColor = IniColorLostFocus
End Sub

Private Sub txtNotaFiscal_GotFocus()
        With TxtNotaFiscal
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub txtNotaFiscal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtOutrasDespesas.SetFocus
End Sub

Private Sub txtNotaFiscal_LostFocus()
        TxtNotaFiscal.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacao_GotFocus()
        txtObservacao.SelLength = txtObservacao.MaxLength
        txtObservacao.BackColor = IniColorGoFocus
        WhereIm = False
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtNotaFiscal.SetFocus
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub TxtOutrasDespesas_GotFocus()
        With TxtOutrasDespesas
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub TxtOutrasDespesas_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then
          If TxtOutrasDespesas.Text <> vbNullString Then
                TxtOutrasDespesas.Text = Format(TxtOutrasDespesas, cMaskCurrency)
          Else
                TxtOutrasDespesas.Text = "0,00"
          End If
          txtPeca.SetFocus
       ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
       End If
End Sub

Private Sub TxtOutrasDespesas_LostFocus()
        TxtOutrasDespesas.BackColor = IniColorLostFocus
        If TxtOutrasDespesas.Text = vbNullString Then TxtOutrasDespesas.Text = "0,00"
End Sub

Private Sub TxtPeca_GotFocus()
        txtPeca.SelLength = txtPeca.MaxLength
        txtPeca.BackColor = IniColorGoFocus
        WhereIm = True
End Sub

Private Sub TxtPeca_KeyPress(KeyAscii As Integer)
     
    
        If KeyAscii = vbKeyReturn Then
             Let SqlDados = "Select * from Cadastro_Peças where Codigo = '" & txtPeca.Text & "' and FlagExclusao = False"
             Set rstPecas = CreateObject("ADODB.Recordset")
             Set rstPecas.ActiveConnection = CnnConexao
                 rstPecas.Open SqlDados, , adOpenForwardOnly, adLockReadOnly
             With rstPecas
                 If .RecordCount > 0 Then
                    IDPeca = !ID_Peça
                    txtPeca.Text = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                    txtDescricao = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                    If TxtQuantidade.Text = "" Then TxtQuantidade.Text = 1
                    TxtUnitario.Text = IIf(IsNull(!PrecoVenda), 0, Format(!PrecoVenda, cMaskCurrency))
                 Else
                    S_ErroBox "Codigo da Peça não foi localizado", _
                              "Verifique se houve o cadastro deste Codigo.", _
                              "Validação de Campo..."
                    txtPeca.SetFocus
                    Exit Sub
                 End If
                 TxtQuantidade.SetFocus
                 Set rstPecas = Nothing
             End With
        End If
       
End Sub

Private Sub TxtPeca_LostFocus()
         txtPeca.BackColor = IniColorLostFocus
End Sub


Private Sub TxtQuantidade_GotFocus()
        With TxtQuantidade
                .SelLength = .MaxLength
                .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
             TxtUnitario.SetFocus
    ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
    End If
End Sub

Private Sub TxtQuantidade_LostFocus()
        If TxtQuantidade.Text = "" Then TxtQuantidade.Text = 1
        TxtQuantidade.BackColor = IniColorLostFocus
End Sub

Private Sub TxtUnitario_GotFocus()
        TxtUnitario.SelLength = TxtUnitario.MaxLength
        TxtUnitario.BackColor = IniColorGoFocus
End Sub

Private Sub TxtUnitario_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                If IDPeca = 0 Or Val(TxtQuantidade.Text) = 0 Then
                   TxtQuantidade.SetFocus
                Else
                     Dim ProdAnt As String
                     Dim Axcont As Integer
                     Dim CelulaAnterior As Integer
                
                    On Error GoTo errSHFlexGridPeçasKeyPress
                
                    With MSHFlexGridEstoque
                            ' preciso verificar se o Peça já foi lançado na grid
                             Let CelulaAnterior = .Row
                             ProdAnt = txtPeca.Text
                             For Axcont = 1 To .Rows - 2
                                .Row = Axcont
                                .Col = 1
                                If .Text = ProdAnt Then
                                      S_ErroBox "Peça já lançado !!!", "Verifique o codigo", "Validação de dados"
                                      txtPeca.SetFocus
                                      Exit Sub
                                End If
                             Next
                     End With
                     
                     With MSHFlexGridEstoque
                            .Row = .Rows - 1
                            .Col = 0: .Text = IDPeca
                            .Col = 1: .Text = IIf(IsNull(txtPeca.Text), vbNullString, txtPeca.Text)
                            .Col = 2: .Text = IIf(IsNull(txtDescricao.Text), vbNullString, txtDescricao.Text)
                            .Col = 3: .Text = IIf(IsNull(TxtQuantidade.Text), 0, TxtQuantidade.Text)
                            .Col = 4: .Text = IIf(IsNull(TxtUnitario.Text), 0, Format(TxtUnitario.Text, cMaskCurrency))
                            .Col = 5: .Text = IIf(IsNull(TxtUnitario.Text), 0, Format(TxtUnitario.Text * IIf(IsNull(TxtQuantidade.Text), 0, TxtQuantidade.Text), cMaskCurrency))
                            .AddItem vbNullString
                            SLastLine MSHFlexGridEstoque
                            .Row = .Rows - 1
                    End With
                End If
                'CnnConexao.Execute "Update Cadastro_Peças " & _
                '                   "Set EntradasTemp = EntradasTemp + " & CDbl(TxtQuantidade.Text) & _
                '                   " where ID_Peça = " & rstPecas!ID_Peça
                IDPeca = 0
                txtPeca.Text = vbNullString
                txtDescricao.Text = vbNullString
                TxtQuantidade.Text = vbNullString
                TxtUnitario.Text = vbNullString
                txtTotal.Text = vbNullString
                SSomaItens
                txtPeca.SetFocus
    ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
    End If

errSHFlexGridPeçasKeyPress:
   S_EndOFMessage
End Sub

Private Sub TxtUnitario_LostFocus()
        TxtUnitario.BackColor = IniColorLostFocus
        TxtUnitario.Text = Format(TxtUnitario, cMaskCurrency)
End Sub

Private Sub SDesmembramento(argFator As String)
        If argFator = vbNullString Then Exit Sub
        If LabelTotalNota.Caption = vbNullString Then
           S_ErroBox "Requisição sem Valor.", _
                     "Lance os itens da Requisição.", _
                     "Validação de Dados"
           Exit Sub
        End If
        If actData.Text = vbNullString Then
           S_ErroBox "Data da Nota Vazia.", _
                     "Preencha a Data da Nota para realizar o fechamento.", _
                     "Validação de Dados"
           Exit Sub
        End If
        
        Dim NovoValor As Currency
        Dim CountVezes As Integer
        Dim ADataE As Date
        Dim Alfabeto As Integer
        
        Let Alfabeto = 64
        
        'Trazer os dias e quantidade
        SHeaderFormaPagamento 2
        SDiasParaFaturar TxtCondicaoPagamento.Text & "/"
        Let NovoValor = Round(CDbl(LabelTotalNota.Caption) / UBound(aDiaFatura), 2)
        
        With MSHFlexGridFormaPagamento
             For CountVezes = 1 To UBound(aDiaFatura)
                If CountVezes = 1 Then
                   If (NovoValor * UBound(aDiaFatura)) <> CDbl(LabelTotalNota.Caption) Then
                      .TextMatrix(CountVezes, 1) = Format(NovoValor + CDbl(LabelTotalNota.Caption) - (NovoValor * UBound(aDiaFatura)), cMaskCurrency)
                   Else
                     .TextMatrix(CountVezes, 1) = Format(NovoValor, cMaskCurrency)
                   End If
                Else
                   .TextMatrix(CountVezes, 1) = Format(NovoValor, cMaskCurrency)
                End If
                
                ADataE = (CDate(actData.Text) + aDiaFatura(CountVezes))
                '.TextMatrix(CountVezes, 0) = F_Zero(TxtIDPedido.Text, 5) & "/" & Chr(Alfabeto + 1)
                .TextMatrix(CountVezes, 0) = "Parcela" & "/" & Chr(Alfabeto + 1)
                .TextMatrix(CountVezes, 2) = Format(ADataE, cMaskDateFour)
                .TextMatrix(CountVezes, 3) = F_Week(ADataE, IniToShowExtenseDate)
                .AddItem vbNullString
                Let Alfabeto = Alfabeto + 1
             Next
             .Row = 1:  .Col = 1
        End With
        mcroundbuttonMenu(11).SetFocus
        S_EndOFMessage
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

Private Sub SHeaderFormaPagamento(argWho As Integer)
        With MSHFlexGridFormaPagamento
             .Clear
             Select Case argWho
                    Case 1
                        .Rows = 1: .Cols = 1: .Row = 0
                        .Col = 0: .Text = "Aqui define a forma de pagamento e seus valores...": .ColWidth(0) = 5000
                    Case 2
                        .Clear: .Rows = 2: .Cols = 4: .Row = 0
                        .Col = 0: .Text = "Nota": .ColWidth(0) = 1500: .CellAlignment = flexAlignCenterCenter: .CellFontBold = True: .CellBackColor = &HC00000: .CellForeColor = &HFFFF&
                        .Col = 1: .Text = "Valor": .ColWidth(1) = 1600: .CellAlignment = flexAlignCenterCenter: .CellFontBold = True: .CellBackColor = &HC00000: .CellForeColor = &HFFFF&
                        .Col = 2: .Text = "Vencimento": .ColWidth(2) = 1500: .CellAlignment = flexAlignCenterCenter: .CellFontBold = True: .CellBackColor = &HC00000: .CellForeColor = &HFFFF&
                        .Col = 3: .Text = "Dia da Semana": .ColWidth(3) = 1550: .CellAlignment = flexAlignCenterCenter: .CellFontBold = True: .CellBackColor = &HC00000: .CellForeColor = &HFFFF&
                        .Row = 1: .Col = 0
             End Select
        End With
End Sub

Private Sub SSomaItens()
        On Error GoTo errorSoma
        Dim TotalItens As Double
        Dim TotalNota As Double
        Dim CountGrid As Integer
        With MSHFlexGridEstoque
             For CountGrid = 1 To .Rows - 1
                 If .TextMatrix(CountGrid, 4) <> vbNullString Then
                    TotalItens = TotalItens + CDbl(.TextMatrix(CountGrid, 5))
                 End If
             Next
        End With
        If TxtOutrasDespesas.Text = vbNullString Then TxtOutrasDespesas.Text = "0,00"
        txtTotalNota.Text = Format(TotalItens + CDbl(TxtOutrasDespesas.Text), cMaskCurrency)
errorSoma:
      S_EndOFMessage
End Sub
