VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form EstoqueEntradaManul 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Entrada no estoque"
   ClientHeight    =   8100
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12900
   Icon            =   "Estoque_EntradaManual.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8100
   ScaleWidth      =   12900
   StartUpPosition =   3  'Windows Default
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
      Left            =   9120
      MaxLength       =   12
      TabIndex        =   48
      Tag             =   "C"
      ToolTipText     =   "Total da Nota "
      Top             =   7320
      Width           =   1455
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
      Height          =   7215
      Index           =   0
      Left            =   0
      TabIndex        =   24
      Top             =   0
      Width           =   11175
      Begin VB.TextBox TxtDescricao 
         Height          =   315
         Left            =   2160
         TabIndex        =   33
         Top             =   2280
         Width           =   6015
      End
      Begin VB.TextBox TxtQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   8280
         MaxLength       =   5
         TabIndex        =   32
         Top             =   2280
         Width           =   615
      End
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Height          =   300
         Index           =   1
         Left            =   1800
         Picture         =   "Estoque_EntradaManual.frx":3AFA
         Style           =   1  'Graphical
         TabIndex        =   31
         ToolTipText     =   "F3 - Consulta Produtos "
         Top             =   2280
         Width           =   375
      End
      Begin VB.TextBox TxtObservacao 
         Height          =   315
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   30
         Top             =   1440
         Width           =   7215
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
         TabIndex        =   29
         Top             =   480
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox TxtIDEstoqueEntrada 
         Alignment       =   1  'Right Justify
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
         Locked          =   -1  'True
         TabIndex        =   28
         Top             =   480
         Width           =   1455
      End
      Begin VB.TextBox TxtTotal 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   10080
         TabIndex        =   27
         Top             =   2280
         Width           =   975
      End
      Begin VB.TextBox TxtUnitario 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9000
         TabIndex        =   26
         Top             =   2280
         Width           =   975
      End
      Begin VB.TextBox txtEstoque 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   7320
         Locked          =   -1  'True
         MaxLength       =   5
         TabIndex        =   25
         Top             =   2280
         Visible         =   0   'False
         Width           =   855
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridEstoque 
         Height          =   4335
         Left            =   120
         TabIndex        =   34
         Top             =   2760
         Width           =   10980
         _ExtentX        =   19368
         _ExtentY        =   7646
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   12582912
         ForeColorFixed  =   16711680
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
      Begin rdActiveDate.ActiveDate actData 
         Height          =   315
         Left            =   7680
         TabIndex        =   35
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
         TabIndex        =   36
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
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo de Barra"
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
         Index           =   7
         Left            =   120
         TabIndex        =   46
         Top             =   2040
         Width           =   1725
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   6
         Left            =   2160
         TabIndex        =   45
         Top             =   2040
         Width           =   1080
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   4
         Left            =   810
         TabIndex        =   44
         Top             =   1440
         Width           =   1260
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   0
         Left            =   1320
         TabIndex        =   43
         Top             =   480
         Width           =   750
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   10
         Left            =   7080
         TabIndex        =   42
         Top             =   480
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   1
         Left            =   870
         TabIndex        =   41
         Top             =   960
         Width           =   1200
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   8
         Left            =   10200
         TabIndex        =   40
         Top             =   2040
         Width           =   555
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   2
         Left            =   9120
         TabIndex        =   39
         Top             =   2040
         Width           =   825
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   3
         Left            =   8280
         TabIndex        =   38
         Top             =   2040
         Width           =   570
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Estoque"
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
         Index           =   5
         Left            =   7320
         TabIndex        =   37
         Top             =   2040
         Visible         =   0   'False
         Width           =   870
      End
   End
   Begin VB.TextBox TxtProduto 
      Alignment       =   1  'Right Justify
      Height          =   315
      Left            =   120
      MaxLength       =   20
      TabIndex        =   23
      Top             =   2280
      Width           =   1695
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   11400
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   12
      Top             =   120
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   13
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
         Picture         =   "Estoque_EntradaManual.frx":4D6C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   14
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
         Picture         =   "Estoque_EntradaManual.frx":4F44
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   15
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Imprimir   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Estoque_EntradaManual.frx":514D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   16
         ToolTipText     =   "Pesquisa"
         Top             =   1920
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
         Picture         =   "Estoque_EntradaManual.frx":534A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   17
         ToolTipText     =   "Exclusão do Banco"
         Top             =   2640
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
         Picture         =   "Estoque_EntradaManual.frx":5553
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   18
         ToolTipText     =   "Gravar ou Alterar um Banco"
         Top             =   3360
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
         Picture         =   "Estoque_EntradaManual.frx":573A
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   19
         ToolTipText     =   "Incluir um novo Banco"
         Top             =   4080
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
         Picture         =   "Estoque_EntradaManual.frx":58C5
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   20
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
         Picture         =   "Estoque_EntradaManual.frx":5A5F
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   21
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
         Picture         =   "Estoque_EntradaManual.frx":5C6B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   22
         ToolTipText     =   "Sair do cadastro de Bancos"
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
         Picture         =   "Estoque_EntradaManual.frx":5E45
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameFechamento 
      Height          =   8055
      Left            =   0
      TabIndex        =   1
      Top             =   9280
      Visible         =   0   'False
      Width           =   12975
      Begin VB.TextBox TxtCondicaoPagamento 
         Height          =   315
         Left            =   4800
         MaxLength       =   30
         TabIndex        =   2
         Top             =   1920
         Width           =   3735
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonTitulo 
         Height          =   975
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   120
         Width           =   12615
         _ExtentX        =   22251
         _ExtentY        =   1720
         Caption         =   "Fechamento Financeiro da Compra"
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridFormaPagamento 
         Height          =   2775
         Left            =   2400
         TabIndex        =   4
         Top             =   2400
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
         Height          =   855
         Index           =   12
         Left            =   6960
         TabIndex        =   5
         ToolTipText     =   "Sair do Fechamento do Pedido."
         Top             =   5640
         Width           =   1575
         _ExtentX        =   2778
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
         Picture         =   "Estoque_EntradaManual.frx":6039
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   11
         Left            =   5160
         TabIndex        =   6
         ToolTipText     =   "Confirma o Fechamento do Pedido"
         Top             =   5640
         Width           =   1575
         _ExtentX        =   2778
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
         Picture         =   "Estoque_EntradaManual.frx":6198
         BackColor       =   14215660
      End
      Begin SimpleCombo.Combo ComboSubGrupo 
         Height          =   315
         Left            =   4800
         TabIndex        =   7
         Top             =   1560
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
         Caption         =   "Parcelamento:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   5
         Left            =   3255
         TabIndex        =   11
         Top             =   1920
         Width           =   1425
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
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   4920
         TabIndex        =   10
         Top             =   1200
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
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   4
         Left            =   2655
         TabIndex        =   9
         Top             =   1200
         Width           =   2025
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
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   0
         Left            =   3645
         TabIndex        =   8
         Top             =   1560
         Width           =   1035
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   10800
      TabIndex        =   47
      Top             =   7320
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
      Picture         =   "Estoque_EntradaManual.frx":64B2
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Label labEmpresa 
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Total da Nota:"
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
      Left            =   7560
      TabIndex        =   49
      Top             =   7425
      Width           =   1515
   End
End
Attribute VB_Name = "EstoqueEntradaManul"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 Option Explicit
Dim rstProdutos As New ADODB.Recordset
Dim rstMovimentacao As New ADODB.Recordset
Dim rstMovimentacaoItens As New ADODB.Recordset
Dim SqlViewProdutos As String
Dim sqlViewMovimentacao  As String
Dim sqlViewMovimentacaoItens As String
Dim lSave As Boolean
Dim FlagEstoque As Boolean
Dim VersaoWin  As String
Dim CountLine As Integer
Dim aDiaFatura() As Integer


Private Sub SToKeyPressConsulta()
     With ToolsSensitiveSearchCadastros
           .PassVarWhoParameters = "Pesquisa_PDV_Produtos"
           .PassVarWhoField = "Produtos"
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
                      cmdFornecedores.CommandText = IIf(IniToShowComboCode, "SPReturn_CadastroFornecedores_Code", "SPReturn_CadastroFornecedores")
                  Set rstFornecedores = cmdFornecedores.Execute(, Array(EmpresaID), adCmdStoredProc)
                  
                  With rstFornecedores
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComFornecedor.Clear
                          ComFornecedor.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstFornecedores = Nothing
                       Set cmdFornecedores = Nothing
                  End With
                  
       S_Message "Carregando SubGrupos..."
                  Dim rstComboSubGrupo As New ADODB.Recordset
                  Dim cmdComboSubGrupo As New ADODB.Command
                  
                  Set cmdComboSubGrupo.ActiveConnection = CnnConexao
                      cmdComboSubGrupo.CommandText = "SP_Cadastro_SubGrupo_Despesas"
                  Set rstComboSubGrupo = cmdComboSubGrupo.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstComboSubGrupo
                       If .RecordCount > 0 Then
                           .MoveFirst
                           ComboSubGrupo.DataArray = .GetRows(.RecordCount)
                           ComboSubGrupo.id = 68
                       End If
                       .Close
                       Set cmdComboSubGrupo = Nothing
                       Set rstComboSubGrupo = Nothing
                  End With
                  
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
                                StoNew
                    End Select
                Else
                    StoNew
                End If
         End With
End Sub

Private Sub SToSearch()
      With ToolsSensitiveSearchCadastros
           .PassVarWhoParameters = "PDV_Cadastro_Produtos|ID_Produto/Codigo/CodigoBarra/DescricaoResumida|ID_Produto/Codigo/CodigoBarra/DescricaoResumida|3|1"
           .PassVarWhoField = "Produtos"
           .PassVarWhoForm = Me.Name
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

        If MsgBox("Deseja realmente Excluir esta Entrada?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

        S_Message "Excluindo registro..."
                   With rstMovimentacao
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_Movimento=" & TxtIDEstoqueEntrada.Text
                        If Not .EOF Then
                          !FlagExclusao = True
                          !LoginExclusao = NomeUsuario
                          !DataExclusao = Date
                          !HoraExclusao = time
                          .Update
                          .Requery
                        End If

                        'Exclui os itens e removimenta o estoque
                        Let SqlViewExclueItens = "Select * " & _
                                                 "From PDV_Eventos_MovimentacaoItens " & _
                                                 "Where PDV_Eventos_MovimentacaoItens.FlagExclusao=False " & _
                                                 "And PDV_Eventos_MovimentacaoItens.ID_Movimento=" & TxtIDEstoqueEntrada.Text
                        rstExclueItens.Open SqlViewExclueItens, CnnConexao, adOpenKeyset, adCmdTable
                        With rstExclueItens
                             If .RecordCount > 0 Then
                                Do While Not .EOF
                                        CnnConexao.Execute "Update PDV_Cadastro_Produtos " & _
                                                           "Set Entradas = Entradas - " & !quantidade & _
                                                           " where ID_Produto = " & !ID_Produto
                                         !FlagExclusao = True
                                         !LoginExclusao = NomeUsuario
                                         !DataExclusao = Date
                                         !HoraExclusao = time
                                         .Update
                                         .Requery
                                         .MoveNext
                                Loop
                             End If
                        End With
                        CnnConexao.Execute "Update Financeiro_Financas " & _
                                       "Set Financeiro_Financas.FlagExclusao=True " & _
                                       ", Financeiro_Financas.LoginExclusao= '" & pUsuarioLogado & "'" & _
                                       ", Financeiro_Financas.DataExclusao=" & Date & _
                                       ", Financeiro_Financas.HoraExclusao=#" & Format(Now, "Long Time") & _
                                       "# Where Financeiro_Financas.ID_Entrada=" & TxtIDEstoqueEntrada.Text
                        
                        
                   End With

        StoNew
        MsgBox "Exclusão feita com sucesso...", vbOKOnly, "Exclusão do Movimento"

GoSToExclude:
        S_EndOFMessage
End Sub


Private Sub SLastLine(aGrade As MSHFlexGrid)
        Let CountLine = 0
        aGrade.SetFocus
        For CountLine = 1 To aGrade.Rows - 1
            SendKeysA 34, True
        Next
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
        With MSHFlexGridEstoque
               .Clear: .Rows = 2: .Cols = 8: .Row = 0
               .Col = 0: .Text = "ID": .ColWidth(0) = 0
               .Col = 1: .Text = "Produto": .ColWidth(1) = 1200
               .Col = 2: .Text = "Descrição": .ColWidth(2) = 5780
               .Col = 3: .Text = "Quantidade": .ColWidth(3) = 1300
               .Col = 4: .Text = "Unitario": .ColWidth(4) = 1300
               .Col = 5: .Text = "Total": .ColWidth(5) = 1300
               .Col = 6: .ColWidth(6) = 0
               .Col = 7: .ColWidth(7) = 0
               .Row = 1
               .Col = 2
         End With

         S_EndOFMessage
End Sub

Private Sub SToReport()

          On Error GoTo errImprimirEntradas
          Dim CountGrid As Integer
          Dim XspaceTotal As Integer
          Dim XspaceUnitario As Integer
       
          If TxtIDEstoqueEntrada.Text = vbNullString Then Exit Sub
       
          SetImpressoraLocalSistema (ImpressoraPDV)
          
    
          Printer.Print Tab(15); "ENTRADA NO ESTOQUE"
          Printer.Print
          Printer.Print "Codigo: " & TxtIDEstoqueEntrada.Text & Space(15) & "Data: " & actData.Text
          Printer.Print
          Printer.Print "Fornecedor: " & ComFornecedor.Text
          Printer.Print "Observação: " & txtObservacao.Text
          Printer.Print Tab(14); "PRODUTOS";
          Printer.Print
          Printer.Print "Codigo Produto                          Quant.    Unitario    Total"
          Printer.Print String(82, "-")
        
          For CountGrid = 1 To MSHFlexGridEstoque.Rows - 1
              If MSHFlexGridEstoque.TextMatrix(CountGrid, 1) <> vbNullString Then
                 If MSHFlexGridEstoque.TextMatrix(CountGrid, 5) >= 100 Then XspaceTotal = 48: XspaceUnitario = 38
                 If MSHFlexGridEstoque.TextMatrix(CountGrid, 5) < 100 Then XspaceTotal = 52: XspaceUnitario = 43
                 If MSHFlexGridEstoque.TextMatrix(CountGrid, 5) < 10 Then XspaceTotal = 52: XspaceUnitario = 44
                 
                 Printer.Print Tab(0); MSHFlexGridEstoque.TextMatrix(CountGrid, 1)
                 Printer.Print Tab(6); MSHFlexGridEstoque.TextMatrix(CountGrid, 2);
                 Printer.Print Tab(41); MSHFlexGridEstoque.TextMatrix(CountGrid, 3);
                 Printer.Print Tab(XspaceUnitario); Format(MSHFlexGridEstoque.TextMatrix(CountGrid, 4), cMaskCurrency);
                 Printer.Print Tab(XspaceTotal); Format(MSHFlexGridEstoque.TextMatrix(CountGrid, 4) * MSHFlexGridEstoque.TextMatrix(CountGrid, 5), cMaskCurrency)
              End If
         Next
         Printer.Print String(82, "-")
         Printer.EndDoc
        
        
errImprimirEntradas:
        S_EndOFMessage

End Sub

Private Sub SToLoad()
         Dim rstItens As New ADODB.Recordset
         Dim SqlViewItens As String
         Dim i As Integer

         On Error GoTo errSToLoad
         StoNew

         If rstMovimentacao.RecordCount = 0 Then GoTo GoSToLoad

         TxtIDEstoqueEntrada.Text = rstMovimentacao!ID_Movimento
         actData.Text = IIf(IsNull(rstMovimentacao!Data), vbNullString, rstMovimentacao!Data)
         If Not IsNull(rstMovimentacao!Observacao) Then txtObservacao.Text = rstMovimentacao!Observacao
         ComFornecedor.id = rstMovimentacao!ID_Fornecedor
         
         
         Let SqlViewItens = "Select * from PDV_Eventos_MovimentacaoItens where PDV_Eventos_MovimentacaoItens.Id_Movimento = " & TxtIDEstoqueEntrada.Text & " and PDV_Eventos_MovimentacaoItens.FlagExclusao = False and PDV_Eventos_MovimentacaoItens.Tipo = 'E'"
         rstItens.Open SqlViewItens, CnnConexao, adOpenKeyset, adCmdTable
         If rstItens.RecordCount = 0 Then GoTo GoSToLoad

         rstItens.MoveLast: rstItens.MoveFirst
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

errSToLoad:
         Exit Sub
End Sub

Private Sub SToSave()
      On Error GoTo GoSToSave
          If TxtIDEstoqueEntrada.Text <> "" Then
              S_ErroBox "Entrada no Estoque não pode ser alterada. Pois já gerou Financeiro. Se precisar, exclua o Lançamento.", "Não pode Alterar Entrada", "Consistência de Dados"
             ComFornecedor.SetFocus
             Exit Sub
          
          
          End If
      
          If ComFornecedor.id < 1 Then
             S_ErroBox "Fornecedor nãO informado", "Informe o Fornecedor", "Consistência de Dados"
             ComFornecedor.SetFocus
             Exit Sub
          End If
          If actData.Text = "" Then
             S_ErroBox "Data de Entrada nãO informada", "Informe a Data", "Consistência de Dados"
             actData.SetFocus
             Exit Sub
          End If

          'não há itens lancados na grid
          MSHFlexGridEstoque.Row = 1
          MSHFlexGridEstoque.Col = 0
          If MSHFlexGridEstoque.Text = vbNullString Then GoTo GoSToSave


         If MsgBox("Deseja Realmente ATUALIZAR O ESTOQUE e o FINANCEIRO ?", _
                             vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                             "Pedido de Gravação...") = vbNo Then GoTo GoSToSave
          
          LabelTotalNota.Caption = txtTotalNota.Text
          SToFechamentoFinanceiro

GoSToSave:

End Sub
'          Dim CountLine As Integer
'          Dim axIDmovimentacao As Long
'          Dim rstEntradas As New ADODB.Recordset
'          Dim cmdEntradas As New ADODB.Command
'          Dim AxIDProduto As Long
'          Dim AxEntradas As Double
'          Dim AxSaidas As Double
'
'          If ComFornecedor.id < 1 Then
'             S_ErroBox "Fornecedor nã informado", "Informe o Fornecedor", "Consistência de Dados"
'             ComFornecedor.SetFocus
'             Exit Sub
'          End If
'
'
'          'não há itens lancados na grid
'          MSHFlexGridEstoque.Row = 1
'          MSHFlexGridEstoque.Col = 0
'          If MSHFlexGridEstoque.Text = vbNullString Then GoTo GoSToSave
'
'          If MsgBox("Deseja Realmente ATUALIZAR O ESTOQUE ?", _
'                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
'                       "Pedido de Gravação...") = vbNo Then GoTo GoSToSave
'
'          S_Message "Gravando Cabeça"
'                 With rstMovimentacao
'                      If TxtIDEstoqueEntrada.Text = vbNullString Then   'inclusao
'                          .AddNew
'                      End If
'                      !ID_Empresa = EmpresaID
'                      !data = actData.Text
'                      !ID_Fornecedor = ComFornecedor.id
'                      !Nome_Fornecedor = ComFornecedor.Text
'                      !Tipo = "E"
'                      !Observacao = TxtObservacao.Text
'
'                      .Update
'                      'rstMovimentacao.Requery
'
'                      axIDmovimentacao = !ID_Movimento
'                End With
'          S_Message "Gravando"
'                        Dim QuantAnterior As Integer
'                        With MSHFlexGridEstoque
'                               For CountLine = 1 To .Rows - 1
'                                   Let QuantAnterior = 0
'
'                                    'procura o equipamento
'                                    .Row = CountLine
'                                    .Col = 0
'                                    If Trim(.Text) <> vbNullString Then
'                                           'movimentação de itens
'                                           If TxtIDEstoqueEntrada.Text = vbNullString Then   'inclusao
'                                               rstMovimentacaoItens.AddNew
'                                           Else
'                                              'alteração
'                                              .Col = 3: QuantAnterior = CDbl(.Text)
'                                              .Col = 6
'                                               If rstMovimentacaoItens.RecordCount > 0 Then rstMovimentacaoItens.MoveFirst
'                                               If .Text <> "" Then
'                                                    rstMovimentacaoItens.Find "ID_MovimentoItem=" & .Text
'                                                    If rstMovimentacaoItens.EOF Then
'                                                        rstMovimentacaoItens.AddNew
'                                                    End If
'                                               Else
'                                                    rstMovimentacaoItens.AddNew
'                                               End If
'                                           End If
'                                           rstMovimentacaoItens!ID_Movimento = axIDmovimentacao
'                                           rstMovimentacaoItens!data = actData.Text
'                                           .Col = 0
'                                           rstMovimentacaoItens!ID_Produto = .Text
'                                           .Col = 3
'                                           rstMovimentacaoItens!quantidade = Replace(Replace(.Text, ".", ""), ",", ".")
'                                           .Col = 4
'                                           rstMovimentacaoItens!Unitario = CDbl(.Text)
'                                           rstMovimentacaoItens!ID_Fornecedor = ComFornecedor.id
'                                           rstMovimentacaoItens!Tipo = "E"
'                                           If Not IsNull(rstMovimentacaoItens!DataCadastro) Then rstMovimentacaoItens!DataCadastro = Date
'                                           rstMovimentacaoItens.Update
'
'                                           'Atualiza o estoque pela movimentação
'                                           .Col = 0
'                                           AxIDProduto = .Text
'
'                                           FAtualizaEstoque AxIDProduto
'
'
'                                 End If
'                                 Next
'                       End With
'
'                       MsgBox "Atualização de estoque concluido...", vbExclamation, "Atualização com sucesso.                 "
'
'                       StoNew
'
'GoSToSave:
'             S_EndOFMessage
'End Sub

Private Sub StoNew()
        S_ShotCutKeyBaseboard rstMovimentacao.AbsolutePosition, rstMovimentacao.RecordCount, Me
        
        ComFornecedor.id = -1
        TxtIDEstoqueEntrada.Text = vbNullString
        actData.Text = vbNullString
        txtObservacao.Text = vbNullString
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
End Sub

Private Sub actData_KeyPress(KeyAscii As Integer)
        On Error GoTo errGoToData
        If KeyAscii = vbKeyReturn Then ComFornecedor.SetFocus
        Exit Sub
        
errGoToData:
        S_EndOFMessage
End Sub

Private Sub actData_LostFocus()
        actData.BackColor = IniColorLostFocus
End Sub


Private Sub butTable_Click(Index As Integer)
        With ToolsSensitiveSearchCadastros
           .PassVarWhoParameters = "PDV_Cadastro_Produtos|ID_Produto/Codigo/CodigoBarra/DescricaoResumida|ID_Produto/Codigo/CodigoBarra/DescricaoResumida|3|1"
           .PassVarWhoField = "Produtos"
           .PassVarWhoForm = Me.Name
           .Show
        End With

        S_EndOFMessage
End Sub


Private Sub ComboSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtCondicaoPagamento.SetFocus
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
               Case vbKeyF8: StoNew
               Case vbKeyEscape: SToExit
               Case vbKeyHome: If Shift = 1 Then SToNextRegister
               Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
               Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
               Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
        End Select

End Sub

Private Sub Form_Load()
        'On Error GoTo errCliente

    S_Message "Janela da Eventos - Entrada de Estoque"
                  Let VersaoWin = "V1.0.0.0 - "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_BackColor Me
                  Show
        
        S_Message "Verificando se existe arquivo..."
                        FlagEstoque = F_ResearchTables("Cadastro_Peças")
        
        S_Message "Verificando se existe arquivo..."
                        If Not FlagEstoque Then
                           S_ErroBox "Tabela não existe...", _
                                     "A tabela Produtos não existe no banco de dados atual...", _
                                     "Verificação de Tabelas..."
                           Exit Sub
                        End If

        S_Message "Estabelecendo conexão com o servidor de dados..."
                        Let SqlViewProdutos = "Select * From  Cadastro_Peças " & _
                                              "Where ((Cadastro_Peças.FlagExclusao)=False)"
                                              
                        Let sqlViewMovimentacao = "Select * From  Eventos_Movimentacao " & _
                                                  "Where Eventos_Movimentacao.FlagExclusao =False " & _
                                                  "and Tipo = 'E'"
                                                  
                        Let sqlViewMovimentacaoItens = "Select * From  Eventos_Movimentacao " & _
                                                       "Where ((PDV_Eventos_MovimentacaoItens.FlagExclusao)=False)"

        S_Message "Abrindo tabela de Produtos..."
                  rstProdutos.Open SqlViewProdutos, CnnConexao, adOpenKeyset, adCmdTable
                  rstMovimentacao.Open sqlViewMovimentacao, CnnConexao, adOpenKeyset, adCmdTable
                 'rstMovimentacaoItens.Open sqlViewMovimentacaoItens, CnnConexao, adOpenKeyset, adCmdTable

        S_Message "Configuração local..."
                        S_ShotCutKeyBaseboard rstMovimentacao.AbsolutePosition, rstMovimentacao.RecordCount, Me

                        SCombos
                        actData.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
                        actData.SetFocus

        S_Message "Titulos da Grade"
                        SGradeTitulo

        S_EndOFMessage
        Exit Sub

errCliente:
          Exit Sub
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

        On Error Resume Next
        
        If FlagEstoque Then
           rstProdutos.Close
           Set rstProdutos = Nothing
           rstMovimentacao.Close
           Set rstProdutos = Nothing
           rstMovimentacaoItens.Close
           Set rstMovimentacaoItens = Nothing
        End If

End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
  
        Select Case Index
                Case 12
                        FrameFechamento.Visible = False
                        MsgBox "Lançamento não gravado. Operador cancelou operação", vbOKOnly, "Operação Cancelada"
                        actData.SetFocus
               Case 11: FrameFechamento.Visible = False: StoSaveFinanceiro
               Case 9: SToExit
               Case 8: StoNew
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

Private Sub MSHFlexGridEstoque_Click()
          SMarcarCelularAtiva MSHFlexGridEstoque.Col, MSHFlexGridEstoque.Row, MSHFlexGridEstoque
End Sub
Private Sub StoSaveFinanceiro()
          On Error GoTo errStoSave
          
          Dim CountLine As Integer
          Dim axIDmovimentacao As Long
          Dim AxEntradas As Double
          Dim AxSaidas As Double
          
          
          S_Message "Gravando Cabeça"
                 With rstMovimentacao
                      If TxtIDEstoqueEntrada.Text = vbNullString Then   'inclusao
                          .AddNew
                      End If
                      !ID_Empresa = EmpresaID
                      !Data = actData.Text
                      !ID_Fornecedor = ComFornecedor.id
                      !tipo = "E"
                      !Observacao = IIf(IsNull(txtObservacao.Text), Null, txtObservacao.Text)
                      !ValorNota = IIf(IsNull(txtTotalNota.Text), 0, Replace(Replace(txtTotalNota.Text, ".", ""), ",", "."))
                      !DataCadastro = Date
                      .Update
                      axIDmovimentacao = !ID_Movimento
                End With
                
                'deleta a movimentação, se existir
                CnnConexao.Execute "Delete * from PDV_Eventos_MovimentacaoItens  " & _
                                   " where ID_Movimento = " & axIDmovimentacao
                                   
          S_Message "Gravando Movimentação dos Produtos"
                        Dim QuantAnterior As Integer
                        With MSHFlexGridEstoque
                               For CountLine = 1 To .Rows - 1
                                    Let QuantAnterior = 0
                                    .Row = CountLine
                                    .Col = 0
                                    If Trim(.Text) <> vbNullString Then
                                           rstMovimentacaoItens.AddNew
                                           rstMovimentacaoItens!ID_Movimento = axIDmovimentacao
                                           rstMovimentacaoItens!Data = actData.Text
                                           rstMovimentacaoItens!ID_Produto = .TextMatrix(.Row, 0)
                                           rstMovimentacaoItens!quantidade = CDbl(.TextMatrix(.Row, 3))
                                           rstMovimentacaoItens!Unitario = CDbl(.TextMatrix(.Row, 4))
                                           rstMovimentacaoItens!ID_Fornecedor = ComFornecedor.id
                                           rstMovimentacaoItens!tipo = "E"
                                           If Not IsNull(rstMovimentacaoItens!DataCadastro) Then rstMovimentacaoItens!DataCadastro = Date
                                           rstMovimentacaoItens.Update

                                           'Produtos
                                           .Col = 0
                                           rstProdutos.MoveLast: rstProdutos.MoveFirst
                                           rstProdutos.Find "ID_Produto=" & .Text
                                           If Not rstProdutos.EOF Then
                                               .Col = 3
                                               rstProdutos!Entradas = IIf(IsNull(rstProdutos!Entradas), 0, rstProdutos!Entradas) + CDbl(.Text) - QuantAnterior
                                               rstProdutos!UltimoPrecoCompra = CDbl(.TextMatrix(.Row, 4))
                                               'rstProdutos!DataUltimaCompra = IIf(IsNull(ActData.Text), Null, CDate(ActData.Text))
                                               rstProdutos!ID_Fornecedor = ComFornecedor.id
                                               rstProdutos.Update
                                               rstProdutos.Requery
                                           End If
                                           
                                           FAtualizaEstoque MSHFlexGridEstoque.TextMatrix(.Row, 0)
                                                       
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
              Dim cmdInsetFinanceiro As New ADODB.Command
              Dim parInsetFinanceiro As New ADODB.Parameter
              Dim CountDetalhes As Integer
              Dim AxObjeto As String
              Dim InsereFinanceiro As String
              
              For CountDetalhes = 1 To MSHFlexGridFormaPagamento.Rows - 1
                    If MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 1) <> vbNullString Then
                        AxObjeto = "PRAZO PAGTO. " & TxtCondicaoPagamento.Text
                        If TxtCondicaoPagamento.Text = "0" Then
                                    'lança no financeiro pago
                                     InsereFinanceiro = "Insert Into Financeiro_Financas (ID_Empresa, DataCadastro, ID_Estabelecimento, ID_TipoDocumento, Documento,  Tipo, ID_SubGrupo, Valor, DataPrevisao, DataVencimento, ID_Entrada, Objeto, FlagStatus, FlagOperacao, DataPagamento, ID_Banco, ValorPago) " & _
                                                        "Values (" & EmpresaID & ", '" & actData.Text & "', " & ComFornecedor.id & ", 8, '" & axIDmovimentacao & "', 'AD', " & ComboSubGrupo.id & ", " & Replace(Replace(MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 1), ".", ""), ",", ".") & ", '" & MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 2) & "', '" & MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 2) & "', " & axIDmovimentacao & ", '" & AxObjeto & "', 1, 0,'" & Date & "', 189," & Replace(Replace(MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 1), ".", ""), ",", ".") & ")"
                        
                        Else
                                     InsereFinanceiro = "Insert Into Financeiro_Financas (ID_Empresa, DataCadastro, ID_Estabelecimento, ID_TipoDocumento, Documento,  Tipo, ID_SubGrupo, Valor, DataPrevisao, DataVencimento, ID_Entrada, Objeto, FlagStatus, FlagOperacao) " & _
                                                        "Values (" & EmpresaID & ", '" & actData.Text & "', " & ComFornecedor.id & ", 8, '" & axIDmovimentacao & "', 'AD', " & ComboSubGrupo.id & ", " & Replace(Replace(MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 1), ".", ""), ",", ".") & ", '" & MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 2) & "', '" & MSHFlexGridFormaPagamento.TextMatrix(CountDetalhes, 2) & "', " & axIDmovimentacao & ", '" & AxObjeto & "', 0, 0" & ")"
                        End If
                         CnnConexao.Execute InsereFinanceiro
                     End If
              Next
              
              MsgBox "Atualização de estoque concluido...", vbExclamation, "Atualização com sucesso.                 "
              StoNew
              Exit Sub
errStoSave:
            MsgBox "Problemas na gravação do lançamento...", vbOKOnly, "Consistencia de Dados."
            S_EndOFMessage
End Sub

Private Sub MSHFlexGridEstoque_DblClick()
        Dim QuantidadeAtual As Integer
        Dim IDEquipamento As Integer
        Dim IDItens As Integer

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
                    CnnConexao.Execute "Update PDV_Cadastro_Produtos " & _
                                        "Set Entradas = Entradas - " & QuantidadeAtual & _
                                        " where ID_Produto = " & IDEquipamento

                    CnnConexao.Execute "Update PDV_Eventos_MovimentacaoItens " & _
                                        "Set PDV_Eventos_MovimentacaoItens.FlagExclusao=True, " & _
                                        "PDV_Eventos_MovimentacaoItens.LoginExclusao='Teste', " & _
                                        "PDV_Eventos_MovimentacaoItens.DataExclusao=" & Date & _
                                        ", PDV_Eventos_MovimentacaoItens.HoraExclusao=#" & Format(Now, "Long Time") & _
                                        "# Where PDV_Eventos_MovimentacaoItens.ID_MovimentoItem=" & IDItens
                End If

               .RemoveItem .Row
           End With
        End If
        SSomaItens

GoMSHFlexGridEstoque:
                    S_EndOFMessage
End Sub


Private Function FDescricaoItem(ArgDescricao As Integer, ArgTipo As Boolean) As String
        Dim rstProdutos As New ADODB.Recordset
         
        rstProdutos.Open "Select ID_Produto, CodigoBarra, DescricaoResumida from PDV_Cadastro_Produtos Where FlagExclusao = False and ID_Produto = " & ArgDescricao, CnnConexao, adOpenKeyset, adCmdTable
        
        If rstProdutos.RecordCount = 0 Then FDescricaoItem = "none"
        If ArgTipo Then
           FDescricaoItem = IIf(IsNull(rstProdutos!DescricaoResumida), "none", rstProdutos!DescricaoResumida)
        Else
           FDescricaoItem = IIf(IsNull(rstProdutos!CodigoBarra), "none", rstProdutos!CodigoBarra)
        End If
        rstProdutos.Close
        Set rstProdutos = Nothing
End Function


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

Private Sub txtObservacao_GotFocus()
        txtObservacao.SelLength = txtObservacao.MaxLength
        txtObservacao.BackColor = IniColorGoFocus
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtProduto.SetFocus
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub TxtProduto_GotFocus()
        txtProduto.SelLength = txtProduto.MaxLength
        txtProduto.BackColor = IniColorGoFocus
End Sub

Private Sub txtProduto_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then
                 If rstProdutos.BOF And rstProdutos.EOF Then Exit Sub
                 rstProdutos.MoveLast:  rstProdutos.MoveFirst
                 rstProdutos.Find "CodigoBarra='" & txtProduto.Text & "'"
                 If Not rstProdutos.EOF Then
                     txtDescricao.Text = IIf(IsNull(rstProdutos!DescricaoResumida), "none", rstProdutos!DescricaoResumida & " " & rstProdutos!Tamanho)
                     TxtUnitario.Text = Format(IIf(IsNull(rstProdutos!ValorCusto), Null, rstProdutos!ValorCusto), cMaskCurrency)
                     txtEstoque.Text = rstProdutos!Entradas - rstProdutos!Saidas
                 Else
                     S_ErroBox "Produto não encontrado", _
                               "Não foi localizado nenhum produto com este código.  Verifique a validade do código...", _
                               "Validação do Produto..."
                               txtProduto.SelLength = txtProduto.MaxLength
                    txtProduto.SetFocus
                    Exit Sub
                End If
                txtQuantidade.SetFocus
        End If
End Sub

Private Sub txtProduto_LostFocus()
         txtProduto.BackColor = IniColorLostFocus
End Sub

Private Sub TxtQuantidade_GotFocus()
        txtQuantidade.SelLength = txtQuantidade.MaxLength
        txtQuantidade.BackColor = IniColorGoFocus
End Sub

Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
             TxtUnitario.SetFocus
    ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
    End If

End Sub

Private Sub TxtQuantidade_LostFocus()
        txtQuantidade.BackColor = IniColorLostFocus
End Sub

Private Sub TxtUnitario_GotFocus()
        TxtUnitario.SelLength = TxtUnitario.MaxLength
        TxtUnitario.BackColor = IniColorGoFocus
End Sub

Private Sub TxtUnitario_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                If txtQuantidade.Text = "" Then txtQuantidade.Text = 1
                If txtQuantidade.Text = 0 Then
                   txtQuantidade.SetFocus
                Else
                     Dim ProdAnt As String
                     Dim Axcont As Integer
                     Dim CelulaAnterior As Integer
                
                    On Error GoTo errSHFlexGridProdutosKeyPress
                
                    With MSHFlexGridEstoque
                            ' preciso verificar se o produto já foi lançado na grid
                             Let CelulaAnterior = .Row
                             ProdAnt = txtProduto.Text
                             For Axcont = 1 To .Rows - 2
                                .Row = Axcont
                                .Col = 1
                                If .Text = ProdAnt Then
                                      S_ErroBox "Produto já lançado !!!", "Verifique o codigo", "Validação de dados"
                                      txtProduto.SetFocus
                                      Exit Sub
                                End If
                             Next
                     End With
                     
                     With MSHFlexGridEstoque
                            .Row = .Rows - 1
                            .Col = 0: .Text = rstProdutos!ID_Produto
                            .Col = 1: .Text = rstProdutos!CodigoBarra
                            .Col = 2: .Text = IIf(IsNull(txtDescricao.Text), vbNullString, txtDescricao.Text)
                            .Col = 3: .Text = IIf(IsNull(txtQuantidade.Text), 0, txtQuantidade.Text)
                            .Col = 4: .Text = IIf(IsNull(TxtUnitario.Text), 0, Format(TxtUnitario.Text, cMaskCurrency))
                            .Col = 5: .Text = IIf(IsNull(TxtUnitario.Text), 0, Format(TxtUnitario.Text * IIf(IsNull(txtQuantidade.Text), 0, txtQuantidade.Text), cMaskCurrency))
                            .AddItem vbNullString
                            .Row = .Rows - 1
                    End With
                End If
                SSomaItens
                txtProduto.Text = vbNullString
                txtDescricao.Text = vbNullString
                txtEstoque.Text = vbNullString
                txtQuantidade.Text = 1
                TxtUnitario.Text = vbNullString
                txtTotal.Text = vbNullString
                txtProduto.SetFocus
    ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
    End If

errSHFlexGridProdutosKeyPress:
   S_EndOFMessage
End Sub

Private Sub TxtUnitario_LostFocus()
        TxtUnitario.BackColor = IniColorLostFocus
        TxtUnitario.Text = Format(TxtUnitario, cMaskCurrency)
End Sub
Private Sub SToFechamentoFinanceiro()
          FrameFechamento.Visible = True
          FrameFechamento.Top = 120
          
          SHeaderFormaPagamento 2
          ComboSubGrupo.SetFocus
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
        txtTotalNota.Text = Format(TotalItens, cMaskCurrency)
errorSoma:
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
                        .Col = 0: .Text = "Nota": .ColWidth(0) = 1500: .CellAlignment = flexAlignRightCenter: .CellFontBold = True: .CellBackColor = &HC00000: .CellForeColor = &HFFFF&
                        .Col = 1: .Text = "Valor": .ColWidth(1) = 1600: .CellAlignment = flexAlignLeftCenter: .CellFontBold = True: .CellBackColor = &HC00000: .CellForeColor = &HFFFF&
                        .Col = 2: .Text = "Vencimento": .ColWidth(2) = 1500: .CellAlignment = flexAlignCenterCenter: .CellFontBold = True: .CellBackColor = &HC00000: .CellForeColor = &HFFFF&
                        .Col = 3: .Text = "Dia da Semana": .ColWidth(3) = 1500: .CellAlignment = flexAlignLeftCenter: .CellFontBold = True: .CellBackColor = &HC00000: .CellForeColor = &HFFFF&
                        .Row = 1: .Col = 0
             End Select
        End With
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
          Exit Sub
          
errSDiasParaFaturar:
          Exit Sub
End Sub



