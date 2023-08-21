VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form VendasProdutosPromocao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Produtos em Promoção"
   ClientHeight    =   6870
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11160
   Icon            =   "Vendas_ProdutosPromocao.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6870
   ScaleWidth      =   11160
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5415
      Left            =   10080
      ScaleHeight     =   5415
      ScaleWidth      =   975
      TabIndex        =   12
      Top             =   960
      Width           =   975
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   510
         TabIndex        =   13
         ToolTipText     =   "Ir para o próximo Classificação Fiscal."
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
         Picture         =   "Vendas_ProdutosPromocao.frx":030A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   480
         TabIndex        =   14
         ToolTipText     =   "Ir para a último Classificação Fiscal."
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
         Picture         =   "Vendas_ProdutosPromocao.frx":0F5C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   15
         ToolTipText     =   "Relatórios"
         Top             =   1200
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
         Picture         =   "Vendas_ProdutosPromocao.frx":1BAE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   16
         ToolTipText     =   "Pesquisa"
         Top             =   2040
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
         Picture         =   "Vendas_ProdutosPromocao.frx":77D0
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   17
         ToolTipText     =   "Exclusão do Classificação Fiscal."
         Top             =   2880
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
         Picture         =   "Vendas_ProdutosPromocao.frx":8622
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   18
         ToolTipText     =   "Gravar ou Alterar um Classificação Fiscal."
         Top             =   3480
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
         Picture         =   "Vendas_ProdutosPromocao.frx":A75C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   19
         ToolTipText     =   "Incluir uma novo Classificação Fiscal."
         Top             =   4200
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
         Picture         =   "Vendas_ProdutosPromocao.frx":ABAE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   20
         ToolTipText     =   "Ir para a primeiro Classificação Fiscal."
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
         Picture         =   "Vendas_ProdutosPromocao.frx":10E54
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   21
         ToolTipText     =   "Voltar para o Classificação Fiscal anterior."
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
         Picture         =   "Vendas_ProdutosPromocao.frx":11AA6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   22
         ToolTipText     =   "Sair do cadastro de Classificação Fiscal."
         Top             =   4800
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
         Picture         =   "Vendas_ProdutosPromocao.frx":126F8
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameProdutoPromocao 
      Height          =   5415
      Index           =   0
      Left            =   120
      TabIndex        =   6
      Top             =   960
      Width           =   9855
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   9240
         Picture         =   "Vendas_ProdutosPromocao.frx":12B4A
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   1320
         Width           =   375
      End
      Begin VB.TextBox txtPorcentagem 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4920
         MaxLength       =   3
         TabIndex        =   5
         ToolTipText     =   "Informe o valor ou a porcentagem para a promoção.  A Porcentagem é fácilmente informada com o sinal de /"
         Top             =   1680
         Width           =   1935
      End
      Begin VB.TextBox txtValor 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2280
         MaxLength       =   12
         TabIndex        =   4
         ToolTipText     =   "Informe o valor ou a porcentagem para a promoção.  A Porcentagem é fácilmente informada com o sinal de /"
         Top             =   1680
         Width           =   1935
      End
      Begin VB.CheckBox cheAplicarImpostos 
         Caption         =   "&Aplicar Impostos ?"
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
         Left            =   6960
         TabIndex        =   30
         Top             =   1680
         Width           =   2535
      End
      Begin VB.CheckBox cheCancelarPromocao 
         Caption         =   "&Cancelar a Promoção ?"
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
         Left            =   4680
         TabIndex        =   29
         Top             =   240
         Width           =   3135
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   2
         Left            =   4200
         Picture         =   "Vendas_ProdutosPromocao.frx":14844
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox txtNomePromocao 
         Height          =   315
         Left            =   2280
         MaxLength       =   50
         TabIndex        =   0
         ToolTipText     =   "Informe o valor ou a porcentagem para a promoção.  A Porcentagem é fácilmente informada com o sinal de /"
         Top             =   240
         Width           =   1935
      End
      Begin rdActiveDate.ActiveDate actDataInicial 
         Height          =   315
         Left            =   2280
         TabIndex        =   1
         Top             =   600
         Width           =   1935
         _ExtentX        =   3413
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
      Begin VB.TextBox txtAutomatico 
         BackColor       =   &H000000C0&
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
         Left            =   8520
         MaxLength       =   20
         TabIndex        =   9
         Top             =   720
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox txtIDPromocao 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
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
         Left            =   7440
         Locked          =   -1  'True
         MaxLength       =   40
         TabIndex        =   8
         Top             =   720
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0080FF80&
         Height          =   375
         Left            =   6360
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   7
         Top             =   720
         Width           =   975
      End
      Begin rdActiveDate.ActiveDate actDataFinal 
         Height          =   315
         Left            =   2280
         TabIndex        =   2
         Top             =   960
         Width           =   1935
         _ExtentX        =   3413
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
      Begin SimpleCombo.Combo comboProduto 
         Height          =   315
         Left            =   2280
         TabIndex        =   3
         Top             =   1320
         Width           =   6975
         _ExtentX        =   12303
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
      Begin MSComctlLib.ListView ListViewPromocoes 
         Height          =   3255
         Left            =   120
         TabIndex        =   27
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   2040
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   5741
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   0
         BackColor       =   14737632
         Appearance      =   1
         NumItems        =   0
      End
      Begin VB.Label labProdutosEmDesconto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "ou %"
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
         Index           =   5
         Left            =   4320
         TabIndex        =   33
         ToolTipText     =   "Informe a data Inicial e Final a promoção."
         Top             =   1680
         Width           =   450
      End
      Begin VB.Label labProdutosEmDesconto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor:"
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
         Left            =   1740
         TabIndex        =   32
         ToolTipText     =   "Informe a data Inicial e Final a promoção."
         Top             =   1680
         Width           =   525
      End
      Begin VB.Label labProdutosEmDesconto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Data Final:"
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
         Index           =   2
         Left            =   1305
         TabIndex        =   31
         ToolTipText     =   "Informe a data Inicial e Final a promoção."
         Top             =   960
         Width           =   960
      End
      Begin VB.Label labProdutosEmDesconto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Produto:"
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
         Left            =   1515
         TabIndex        =   26
         ToolTipText     =   "Informe a data Inicial e Final a promoção."
         Top             =   1320
         Width           =   750
      End
      Begin VB.Label labProdutosEmDesconto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nome da Promoção:"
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
         Left            =   120
         TabIndex        =   11
         ToolTipText     =   "Informe a data Inicial e Final a promoção."
         Top             =   240
         Width           =   2145
      End
      Begin VB.Label labProdutosEmDesconto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Data Inicial:"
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
         Index           =   1
         Left            =   1230
         TabIndex        =   10
         ToolTipText     =   "Informe a data Inicial e Final a promoção."
         Top             =   600
         Width           =   1035
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   9120
         Picture         =   "Vendas_ProdutosPromocao.frx":1653E
         Top             =   120
         Width           =   480
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   11160
      _ExtentX        =   19685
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
      Picture         =   "Vendas_ProdutosPromocao.frx":16848
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   11640
      X2              =   0
      Y1              =   6480
      Y2              =   6480
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   0
      Left            =   10440
      TabIndex        =   25
      ToolTipText     =   "Ajuda. Informações sobre o cadatro de Cliente."
      Top             =   6480
      Width           =   615
      VariousPropertyBits=   19
      PicturePosition =   327683
      Size            =   "1085;661"
      Picture         =   "Vendas_ProdutosPromocao.frx":1919E
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   8880
      TabIndex        =   24
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   6480
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
End
Attribute VB_Name = "VendasProdutosPromocao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Rem ***
' 20/10/06 - Rogério - Diminuir a fonte do caption do banner
Rem ***

Option Explicit
Dim rstPromocao As New ADODB.Recordset
Dim SqlViewPromocao As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiPromocaoID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SCombo()
        S_Message "Carregando produtos..."
                  Dim rstProduto As New ADODB.Recordset
                  Dim cmdProduto As New ADODB.Command
                  
                  Set cmdProduto.ActiveConnection = CnnConexao
                      cmdProduto.CommandText = IIf(IniToShowComboCode, "SPReturn_VendasCadastroProdutos_Code", "SPReturn_VendasCadastroProdutos")
                  Set rstProduto = cmdProduto.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstProduto
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboProduto.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstProduto = Nothing
                       Set cmdProduto = Nothing
                  End With
                  
        S_EndOFMessage
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstPromocao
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

Private Sub SToReport()
          S_Reports "rptVendasProdutosEmPromocao.rpt", "Vendas_ProdutosEmPromocao", cOpcaoDireta, IIf(Trim(txtIDPromocao.Text) = vbNullString, 0, txtIDPromocao.Text)
          S_EndOFMessage
End Sub

Private Sub SViewPromocao()
        Dim Criterio As String

        Let Criterio = "ID_Promocao=" & Trim(Mid((ListViewPromocoes.SelectedItem.Key), 4, Len(ListViewPromocoes.SelectedItem.Key) - 3))

        With rstPromocao
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SListViewPromocoes()
        S_Message "Carregando Consulta..."
                  Dim rstListViewPromocoes As New ADODB.Recordset
                  Dim cmdListViewPromocoes As New ADODB.Command

                  Set cmdListViewPromocoes.ActiveConnection = CnnConexao
                      cmdListViewPromocoes.CommandText = "SPVendas_ReturnProdutosEmPromocao"
                  Set rstListViewPromocoes = cmdListViewPromocoes.Execute(, Array(txtNomePromocao.Text, EmpresaID), adCmdStoredProc)

        S_Message "Cria o cabecalho..."
                    With ListViewPromocoes
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Iniciano em", 1000, lvwColumnCenter
                           .ColumnHeaders.Add , , "Encerrando em", 1300, lvwColumnCenter
                           .ColumnHeaders.Add , , "Produto", 3000, lvwColumnLeft
                           .ColumnHeaders.Add , , "Valor", 1000, lvwColumnRight
                           .ColumnHeaders.Add , , "%", 800, lvwColumnRight
                           .ColumnHeaders.Add , , "Cancelado? ", 1200, lvwColumnCenter
                           .ColumnHeaders.Add , , "Impostos ?", 1000, lvwColumnCenter
                     End With

        S_Message "Carga de registro..."
                  With rstListViewPromocoes
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiPromocaoID = ListViewPromocoes.ListItems.Add(, "ID" & Str(!ID_Promocao), !ID_Promocao)
                                   LiPromocaoID.SubItems(1) = IIf(IsNull(!DataInicial), vbNullString, !DataInicial)
                                   LiPromocaoID.SubItems(2) = IIf(IsNull(!DataFinal), vbNullString, !DataFinal)
                                   LiPromocaoID.SubItems(3) = IIf(IsNull(!Produto), vbNullString, !Produto)
                                   LiPromocaoID.SubItems(4) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                   LiPromocaoID.SubItems(5) = Format(IIf(IsNull(!Porcentagem), 0, !Porcentagem), cMaskCurrency)
                                   LiPromocaoID.SubItems(6) = IIf(!FlagCancelaPromocao, "Sim", "Não")
                                   LiPromocaoID.SubItems(7) = IIf(!FlagAplicarImpostos, "Sim", "Não")

                                   .MoveNext
                           Loop
                        End If
                   End With

        rstListViewPromocoes.Close
        Set rstListViewPromocoes = Nothing
        S_ListViewColor Me, ListViewPromocoes, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstPromocao, MOVE_FIRST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstPromocao, MOVE_PREVIOUS, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstPromocao, MOVE_NEXT, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstPromocao, MOVE_LAST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Vendas_ProdutosEmPromocao|ID_Promocao/NomePromocao/DataInicial/DataFinal|ID_Promocao/NomePromocao/DataInicial/DataFinal|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           'On Error GoTo 0
        Else
           'On Error GoTo errGoSToExclude
        End If

        If Trim(txtIDPromocao.Text) = vbNullString Then
           S_ErroBox "Sem Promocao de Produtos ativa...", "Para poder excluir é necessário que o Promocao de Produtos esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If

        If MsgBox("Deseja realmente Excluir este Promocao de Produtos ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse

        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Vendas_ProdutosEmPromocao", txtIDPromocao.Text, "Promocao") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewPromocoes

GoSToExcluse:
        S_EndOFMessage
        Exit Sub

errGoSToExclude:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToExclude", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           'On Error GoTo 0
        Else
           'On Error GoTo errGoSToSave
        End If

        S_Message "Consistindo  dados para gravação..."
                    If Not FPromocao("Porcentagem") Then Exit Sub
                    If Not FPromocao("Produto") Then Exit Sub
                    If Not FPromocao("Nome") Then Exit Sub

        S_Message "Gravando..."
                    With rstPromocao
                           If Trim(txtIDPromocao.Text) = vbNullString Then
                               .AddNew
                           Else
                               .Find "ID_Promocao=" & txtIDPromocao.Text, , adSearchBackward
                               If Not rstPromocao.EOF Then
                                  If MsgBox("Promocao de Produtos já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                               Else
                                  .AddNew
                               End If
                            End If

                            !ID_Empresa = EmpresaID
                            !NomePromocao = IIf(Trim(txtNomePromocao.Text) = vbNullString, Null, txtNomePromocao.Text)
                            !DataInicial = IIf(Trim(actDataInicial.Text) = vbNullString, Null, actDataInicial.Text)
                            !DataFinal = IIf(Trim(actDataFinal.Text) = vbNullString, Null, actDataFinal.Text)
                            !ID_Produto = comboProduto.ID
                            !Valor = CDbl(IIf(Trim(TxtValor.Text) = vbNullString, "0", TxtValor.Text))
                            !Porcentagem = CDbl(IIf(Trim(txtPorcentagem.Text) = vbNullString, "0", txtPorcentagem.Text))
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update

                            SPosicionamento
                   End With

        SListViewPromocoes

        Let lSave = False: S_Buttom "IO", lSave, Me

GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToSave", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToNew()
        Dim Controles As Control

        If IniToEnvironmentTratamentoDeErros Then
           'On Error GoTo 0
        Else
           'On Error GoTo errGoSToNew
        End If

        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                             If TypeOf Controles Is Combo Then Controles.ID = 0
                             If TypeOf Controles Is ActiveDate Then Controles.Text = vbNullString
                        Next
                        txtNomePromocao.SetFocus

        Let lSave = False: S_Buttom "IO", lSave, Me
        Let pRecordCountActual = rstPromocao.RecordCount
        S_ShotCutKeyBaseboard rstPromocao.AbsolutePosition, rstPromocao.RecordCount, Me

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

Private Sub SToLoad()
           If IniToEnvironmentTratamentoDeErros Then
              'On Error GoTo 0
           Else
               'On Error GoTo errGoSToLoad
           End If

        SToNew

        With rstPromocao
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad

               S_Message "Carregando do informação do banco de dados..."
                          txtIDPromocao.Text = !ID_Promocao
                          txtNomePromocao.Text = IIf(IsNull(!NomePromocao), vbNullString, !NomePromocao)
                          actDataInicial.Text = IIf(IsNull(!DataInicial), vbNullString, !DataInicial)
                          actDataFinal.Text = IIf(IsNull(!DataFinal), vbNullString, !DataFinal)
                          comboProduto.ID = IIf(IsNull(!ID_Produto), 0, !ID_Produto)
                          TxtValor.Text = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                          txtPorcentagem.Text = Format(IIf(IsNull(!Porcentagem), 0, !Porcentagem), cMaskCurrency)
                          If IsNull(!DataCadastro) Then !DataCadastro = Date

                          S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With

GoSToLoad:
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Function FPromocao(argFields As String)
        Dim Flag As Boolean
        Let Flag = True

        S_Message "Consistencia dos dados..."
        Select Case argFields
               Case "Porcentagem"
                    If Trim(TxtValor.Text) = vbNullString And Trim(txtPorcentagem.Text) = vbNullString Then
                       S_ErroBox "Não foi informado o Valor nem a Porcentagem para a promoção.", _
                                 "Informe um valor e/ou a porcentagem.", _
                                 "Validação de Campo."
                       Flag = False
                    End If
               Case "Valor"
                    If Trim(TxtValor.Text) = vbNullString Then
                       S_ErroBox "O Valor do produto na promoção não foi informado.", _
                                 "Informe o valor do produto que deseja a promoção.", _
                                 "Validação de Campo."
                       Flag = False
                    End If
               Case "Produto"
                    If comboProduto.ID = 0 Then
                       S_ErroBox "O produto não foi informado.", _
                                 "Informe o produto que deseja a promoção.", _
                                 "Validação de Campo."
                       Flag = False
                    End If
               Case "Nome"
                    If Trim(txtNomePromocao.Text) = vbNullString Then
                       S_ErroBox "O nome da Promoção de Produtos não foi preenchida...", _
                                 "Informe o Nome da Promoção de Produtos que deseja.", _
                                 "Validação de Campo."
                       Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case argFields
                  Case "Porcentagem": txtPorcentagem.SetFocus
                  Case "Valor": TxtValor.SetFocus
                  Case "Produto": comboProduto.SetFocus
                  Case "Nome": txtNomePromocao.SetFocus
           End Select
        End If

        FPromocao = Flag
        S_EndOFMessage
End Function

Private Sub actDataFinal_GotFocus()
        With actDataFinal
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataFinal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           comboProduto.SetFocus
        End If
End Sub

Private Sub actDataFinal_LostFocus()
        actDataFinal.BackColor = IniColorLostFocus
End Sub

Private Sub actDataInicial_GotFocus()
        With actDataInicial
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataInicial_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           actDataFinal.SetFocus
        End If
End Sub

Private Sub actDataInicial_LostFocus()
        actDataInicial.BackColor = IniColorLostFocus
End Sub

Private Sub cheAplicarImpostos_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
        End If
End Sub

Private Sub cheCancelarPromocao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
        End If
End Sub

Private Sub comboProduto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FPromocao("Produto") Then TxtValor.SetFocus
        End If
End Sub

Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = CommandButtonRodape(Index).ToolTipText
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
                  Case vbKeyF4: SToReport
                  Case vbKeyF5: SToSearch
                  Case vbKeyF6: SToExclude
                  Case vbKeyF7: SToSave
                  Case vbKeyF8: SToNew
                  Case vbKeyHome: If Shift = 1 Then SToNextRegister
                  Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
                  Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
                  Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
                  Case vbKeyEscape: SToExit
                  Case vbKeyControl
                          Let CountControl = CountControl + 1
                          Select Case CountControl
                                    Case 0: txtNomePromocao.SetFocus
                                    Case 1: ListViewPromocoes.SetFocus
                                    Case Else
                                           Let CountControl = 0
                                           txtNomePromocao.SetFocus
                          End Select
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           ''On Error GoTo 0
        Else
           ''On Error GoTo errGoForm_Load
        End If

        S_Message "Janela da Tabela de Promocao de Produtos..."
                  Let VersaoWin = "V1.0.0.2 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Tabela de Promocao de Produtos", "Promoção", False, True
                  Show

        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_ProdutosEmPromocao") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewPromocao = "Select * " & _
                                        "From Vendas_ProdutosEmPromocao " & _
                                        "Where (((Vendas_ProdutosEmPromocao.FlagExclusao)=False) and ((Vendas_ProdutosEmPromocao.ID_Empresa)=" & EmpresaID & ")) " & _
                                        "Order By Vendas_ProdutosEmPromocao.NomePromocao"

        S_Message "Abrindo banco de dados..."
                  Set rstPromocao = CreateObject("ADODB.RecordSet")
                  Set rstPromocao.ActiveConnection = CnnConexao
                  rstPromocao.Open SqlViewPromocao, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  Let lSave = False: S_Buttom "IO", lSave, Me
                  Let CountControl = 1
                  S_ShotCutKeyBaseboard rstPromocao.AbsolutePosition, rstPromocao.RecordCount, Me
                  Let pRecordCountActual = rstPromocao.RecordCount
                  SCombo
                  SListViewPromocoes

        S_Message "Posicionamento de registro..."
                  SPosicionamento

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
        'On Error Resume Next

        rstPromocao.Close
        Set rstPromocao = Nothing

        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewPromocoes_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewPromocoes, ColumnHeader.Index - 1
End Sub

Private Sub ListViewPromocoes_DblClick()
        SViewPromocao
End Sub

Private Sub ListViewPromocoes_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewPromocao
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Dim CountForButton As Integer
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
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

Private Sub mcroundbuttonMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = mcroundbuttonMenu(Index).ToolTipText
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Promocao..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstPromocao
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_Promocao=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If

        S_EndOFMessage
End Sub

Private Sub txtNomePromocao_GotFocus()
        With txtNomePromocao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNomePromocao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FPromocao("Nome") Then
              With rstPromocao
                   If .RecordCount > 0 Then
                      .MoveLast: .MoveFirst
                      .Find "NomePromocao='" & txtNomePromocao.Text & "'"
                      If Not .EOF Then SListViewPromocoes ' SToLoad
                   End If
              End With
              actDataInicial.SetFocus
           End If
        End If
End Sub

Private Sub txtNomePromocao_LostFocus()
        txtNomePromocao.BackColor = IniColorLostFocus
        SListViewPromocoes
End Sub

Private Sub txtPorcentagem_GotFocus()
        With txtPorcentagem
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPorcentagem_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FPromocao("Porcentagem") Then
              If IniRegisterFieldLast Then SToSave
           End If
        End If
End Sub

Private Sub txtPorcentagem_LostFocus()
        txtPorcentagem.BackColor = IniColorLostFocus
End Sub

Private Sub txtValor_GotFocus()
        With TxtValor
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtPorcentagem.SetFocus
        End If
End Sub

Private Sub txtValor_LostFocus()
        TxtValor.BackColor = IniColorLostFocus
End Sub
