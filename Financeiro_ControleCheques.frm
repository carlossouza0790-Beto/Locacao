VERSION 5.00
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form FinanceiroControleCheques 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Controle de Cheques"
   ClientHeight    =   7425
   ClientLeft      =   45
   ClientTop       =   420
   ClientWidth     =   12345
   Icon            =   "Financeiro_ControleCheques.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Picture         =   "Financeiro_ControleCheques.frx":0C9A
   ScaleHeight     =   7425
   ScaleWidth      =   12345
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   10920
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   26
      Top             =   1080
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   27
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
         Picture         =   "Financeiro_ControleCheques.frx":629C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   28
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
         Picture         =   "Financeiro_ControleCheques.frx":6474
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   29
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
         Picture         =   "Financeiro_ControleCheques.frx":667D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   30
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
         Picture         =   "Financeiro_ControleCheques.frx":687A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   31
         ToolTipText     =   "Exclusão do Fornecedor."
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
         Picture         =   "Financeiro_ControleCheques.frx":6A83
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   32
         ToolTipText     =   "Gravar ou Alterar um Fornecedor."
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
         Picture         =   "Financeiro_ControleCheques.frx":6C6A
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   33
         ToolTipText     =   "Incluir um novo Cliente."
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
         Picture         =   "Financeiro_ControleCheques.frx":6DF5
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   34
         ToolTipText     =   "Borracha - Limpa campos da Tela"
         Top             =   4080
         Visible         =   0   'False
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Limpar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Financeiro_ControleCheques.frx":6F8F
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   35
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
         Picture         =   "Financeiro_ControleCheques.frx":73E1
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   36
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
         Picture         =   "Financeiro_ControleCheques.frx":75ED
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   10
         Left            =   0
         TabIndex        =   37
         ToolTipText     =   "Sair do cadastro de Fornecedores"
         Top             =   4800
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1296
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
         Picture         =   "Financeiro_ControleCheques.frx":77C7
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
      Height          =   5775
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   960
      Width           =   10695
      Begin VB.TextBox TxtDocumento 
         Height          =   315
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   24
         Top             =   4320
         Width           =   1815
      End
      Begin VB.TextBox txtCheque 
         Height          =   315
         Left            =   2160
         MaxLength       =   15
         TabIndex        =   22
         Top             =   3840
         Width           =   1815
      End
      Begin VB.TextBox TxtValorPago 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   20
         Top             =   4800
         Width           =   1815
      End
      Begin VB.TextBox txtHistorico 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   2160
         MaxLength       =   80
         TabIndex        =   16
         ToolTipText     =   "Objeto da Receita"
         Top             =   5280
         Width           =   7455
      End
      Begin VB.TextBox TxtIDControleCheque 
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
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   480
         Width           =   1095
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
         TabIndex        =   1
         Top             =   480
         Visible         =   0   'False
         Width           =   975
      End
      Begin SimpleCombo.Combo cmbFornecedor 
         Height          =   315
         Left            =   2160
         TabIndex        =   3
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
      Begin SimpleCombo.Combo CboSubGrupo 
         Height          =   315
         Left            =   2160
         TabIndex        =   8
         Top             =   1440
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
      Begin rdActiveDate.ActiveDate actVencimento 
         Height          =   315
         Left            =   2160
         TabIndex        =   9
         Top             =   2880
         Width           =   1785
         _ExtentX        =   3149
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
      Begin rdActiveDate.ActiveDate actRegistro 
         Height          =   315
         Left            =   2160
         TabIndex        =   10
         Top             =   2400
         Width           =   1785
         _ExtentX        =   3149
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
      Begin rdActiveDate.ActiveDate actPagamento 
         Height          =   315
         Left            =   2160
         TabIndex        =   14
         Top             =   3360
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
      Begin SimpleCombo.Combo CboBanco 
         Height          =   315
         Left            =   2160
         TabIndex        =   19
         Top             =   1920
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
         Caption         =   "Documento:"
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
         Left            =   810
         TabIndex        =   25
         Top             =   4440
         Width           =   1200
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº Cheque:"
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
         Index           =   3
         Left            =   870
         TabIndex        =   23
         Top             =   3960
         Width           =   1140
      End
      Begin VB.Label TxtStatus 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   315
         Left            =   7800
         TabIndex        =   21
         Top             =   480
         Width           =   1605
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Banco: "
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
         Index           =   2
         Left            =   1245
         TabIndex        =   18
         Top             =   1995
         Width           =   765
      End
      Begin VB.Label LabelFinancas 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Histórico:"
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
         Left            =   1080
         TabIndex        =   17
         Top             =   5280
         Width           =   945
      End
      Begin VB.Label LabelFinancas 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Pagamento:"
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
         Index           =   6
         Left            =   825
         TabIndex        =   15
         Top             =   3480
         Width           =   1185
      End
      Begin VB.Label LabelFinancas 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Cheque:"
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
         Index           =   14
         Left            =   615
         TabIndex        =   13
         Top             =   4920
         Width           =   1395
      End
      Begin VB.Label LabelFinancas 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vencimento:"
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
         TabIndex        =   12
         Top             =   3000
         Width           =   1245
      End
      Begin VB.Label LabelFinancas 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Registro:"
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
         Index           =   3
         Left            =   1125
         TabIndex        =   11
         Top             =   2505
         Width           =   885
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
         Left            =   810
         TabIndex        =   6
         Top             =   960
         Width           =   1200
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Lançamento:"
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
         Left            =   720
         TabIndex        =   5
         Top             =   480
         Width           =   1290
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Centro de Custo:"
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
         Left            =   300
         TabIndex        =   4
         Top             =   1485
         Width           =   1710
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   12345
      _ExtentX        =   21775
      _ExtentY        =   1614
      BackColor       =   14737632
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
      Picture         =   "Financeiro_ControleCheques.frx":79BB
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   10320
      TabIndex        =   38
      Top             =   6840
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
      Picture         =   "Financeiro_ControleCheques.frx":79D7
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "Financeiro_ControleCheques.frx":7BC0
      Top             =   6840
      Width           =   5700
   End
End
Attribute VB_Name = "FinanceiroControleCheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim rstControleCheques As New ADODB.Recordset

Private Sub SToLastRegister()
        F_NavigateRegister rstControleCheques, MOVE_LAST, Me
        SToLoad
End Sub

Private Sub SToNextRegister()
        F_NavigateRegister rstControleCheques, MOVE_NEXT, Me
        SToLoad
End Sub
               
Private Sub SToPreviousRegister()
        F_NavigateRegister rstControleCheques, MOVE_PREVIOUS, Me
        SToLoad
End Sub
               
Private Sub SToFirstRegister()
        F_NavigateRegister rstControleCheques, MOVE_FIRST, Me
        SToLoad
End Sub

Private Sub SOpenTable(argForm As String, argView As String, argFlag As Boolean)
 S_Message "Estabelecendo comunicação com o servidor.."
          If argFlag Then rstControleCheques.Close
          Let SqlView = "Select * From Financeiro_ControleCheques "
          rstControleCheques.Open SqlView, CnnConexao, adOpenKeyset, adCmdTable
End Sub
Private Sub SToExclude()
        On Error GoTo errGoSToExclude
        Dim Flag As Boolean
        
        If Trim(TxtIDControleCheque.Text) = vbNullString Then
           S_ErroBox "Sem Lançamento ativo...", _
                     "Para poder Cancelar é necessário que o Lançamento esteja ativo em tela.", _
                     "Cancelamento abortado..."
           GoTo GoSTExclude
        End If
                    
        If MsgBox("Deseja realmente Cancelar este Lançamento ?", _
                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                      "Pedido de Cancelamento...") = vbNo Then GoTo GoSTExclude
                    
        S_Message "Excluindo registro..."
                        If F_ExcludeRegister("Financeiro_ControleCheques", TxtIDControleCheque.Text, "ControleCheques") Then
                           MsgBox "Cancelamento concluido com sucesso...", vbExclamation, "Cancelamento de Registro"
                           txtStatus.Caption = "CANCELADO"
                           SOpenTable "Financeiro_ControleCheques", SqlView, True
                           SPosicionamento
                        Else
                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                        End If
 
GoSTExclude:
            S_EndOFMessage
            Exit Sub

errGoSToExclude:
        S_EndOFMessage
End Sub
Private Sub SToReport()
          ReDim pToReportOption(0 To 2, 0 To 2)
          pToReportOption(0, 0) = "ControleChequesEmitidos": pToReportOption(0, 1) = 1
          S_ReportsFinanceiros "rptControleCheques.rpt", "Financeiro_ControleCheques", cOpcaoInDireta, IIf(Trim(TxtIDControleCheque.Text) = vbNullString, 0, TxtIDControleCheque.Text)
End Sub

Private Sub SMSHFlexGridFinancas(argID As Integer)
        On Error Resume Next
        Let SqlView = "ID_ControleCheques=" & argID
        SToNew
        With rstControleCheques
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                .Find SqlView
                If Not .EOF Then SToLoad
             End If
        End With
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoParameters = "Financeiro_ControleCheques|ID_ControleCheques/DataRegistro/Documento/Nome|ID_ControleCheques/DataRegistro/Documento/Nome|2|3"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .PassVarWhoSql = "SP_Return_ControleCheques"
             .Show
        End With
        S_EndOFMessage
End Sub

Private Sub SToSearchNumber()
             Dim Busca As String
          
             Let Busca = InputBox("Informe o número do Lançamento que deseja localizar.", "Busca pelo Número do Lançamento.")
             If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
                 With rstControleCheques
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_ControleCheques=" & Busca
                        If Not .EOF Then
                           SToLoad
                        Else
                            S_ErroBox "Nenhum Lançamento foi encontrado com o número pedido.", _
                                      "Refaça a busca ou chame relatórios e verique se existe o Lançamento que procura.", _
                                      "Busca sem sucesso..."
                        End If
                 End With
            Else
                S_ErroBox "Informação inadequada.", _
                          "O que foi informado não é número de Lançamento.", _
                          "Busca cancelada..."
            End If
         S_EndOFMessage
End Sub

Private Sub SToLoad()
        On Error GoTo errGoSToLoad
        
        SToNew
        With rstControleCheques
             If .BOF Then GoTo GoSToLoad
             If .EOF Then GoTo GoSToLoad
             TxtIDControleCheque.Text = F_Zero(Str(!ID_ControleCheques), 5)
             If Not IsNull(!ID_Fornecedor) Then cmbFornecedor.id = !ID_Fornecedor
             If Not IsNull(!ID_SubGrupo) Then CboSubGrupo.id = !ID_SubGrupo
             If Not IsNull(!ID_Banco) Then CboBanco.id = !ID_Banco
             If Not IsNull(!Documento) Then TxtDocumento.Text = !Documento
             If Not IsNull(!DataRegistro) Then actRegistro.Text = !DataRegistro
             If Not IsNull(!ValorPago) Then TxtValorPago.Text = Format(!ValorPago, cMaskCurrency)
             If Not IsNull(!DataVencimento) Then actVencimento.Text = !DataVencimento
             If Not IsNull(!Cheque) Then txtCheque.Text = !Cheque
             If Not IsNull(!DataPagamento) Then actPagamento.Text = !DataPagamento
             If Not IsNull(!Historico) Then txtHistorico.Text = !Historico
             txtStatus.Caption = IIf(Len(Trim(actPagamento.Text)) = 0, "A PAGAR", "PAGO")
        End With
GoSToLoad:

errGoSToLoad:
    S_EndOFMessage
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstControleCheques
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

Private Sub SToSave()
        On Error GoTo errGoSToSave

        Dim Alterou As Boolean
        
        S_Message "Consistindo dos dados para gravação..."
                    If Not FControleCheques("Fornecedor") Then GoTo GoSToSave
                    If Not FControleCheques("Grupos") Then GoTo GoSToSave
                    If Not FControleCheques("Banco") Then GoTo GoSToSave
                    If Not FControleCheques("Documento") Then GoTo GoSToSave
                    If Not FControleCheques("Vencimento") Then GoTo GoSToSave
                    If Not FControleCheques("Valor") Then GoTo GoSToSave
                    If Not FControleCheques("ValorPago") Then GoTo GoSToSave
                    If Not FControleCheques("Pagamento") Then GoTo GoSToSave
                    If Not FControleCheques("Cheque") Then GoTo GoSToSave
         
         S_Message "Gravando..."
                    With rstControleCheques
                           If Trim(TxtIDControleCheque.Text) = vbNullString Then
                               .AddNew
                           Else
                               If .RecordCount > 0 Then .MoveFirst
                               .Find "ID_ControleCheques=" & TxtIDControleCheque.Text
                               If Not .EOF Then
                                  If MsgBox("Lançamento já existe. Deseja altera-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                  Alterou = True
                               Else
                                  .AddNew
                               End If
                            End If
                            
                           !ID_Empresa = EmpresaID
                           !ID_Fornecedor = cmbFornecedor.id
                           !ID_SubGrupo = CboSubGrupo.id
                           !ID_Banco = CboBanco.id
                           !ID_SubGrupo = CboSubGrupo.id
                           !DataRegistro = IIf(Trim(actRegistro.Text) = vbNullString, Null, actRegistro.Text)
                           !Documento = IIf(Trim(TxtDocumento.Text) = vbNullString, Null, TxtDocumento.Text)
                           !Cheque = IIf(Trim(txtCheque.Text) = vbNullString, Null, txtCheque.Text)
                           !ValorPago = CDbl(IIf(Trim(TxtValorPago.Text) = vbNullString, "0", TxtValorPago.Text))
                           !DataVencimento = IIf(Trim(actVencimento.Text) = vbNullString, Null, actVencimento.Text)
                           !Historico = IIf(Trim(txtHistorico.Text) = vbNullString, vbNullString, txtHistorico.Text)
                           !DataPagamento = IIf(actPagamento.Text = vbNullString, Null, actPagamento.Text)
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                           TxtIDControleCheque.Text = F_Zero(Str(!ID_ControleCheques), 5)
                           txtStatus.Caption = IIf(IsNull(actPagamento.Text), "A PAGAR", "PAGO")
                    End With
                    Alterou = False
                    MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                    cmbFornecedor.SetFocus
        
GoSToSave:

errGoSToSave:
    S_EndOFMessage
End Sub

Private Sub SCombos()
        S_Message "Carregando clientes..."
                  Dim rstCombo As New ADODB.Recordset
                  Dim cmdCombo As New ADODB.Command
                  
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = "Pesquisa_Fornecedores"
                  Set rstCombo = cmdCombo.Execute(, EmpresaID, adCmdStoredProc)
                  With rstCombo
                      If .RecordCount > 0 Then
                         .MoveLast: .MoveFirst
                         cmbFornecedor.DataArray = .GetRows(.RecordCount)
                      End If
                      .Close
                      Set rstCombo = Nothing
                  End With
                                                 
       S_Message "Carregando SubGrupo..."
                Set cmdCombo.ActiveConnection = CnnConexao
                    cmdCombo.CommandText = IIf(IniToShowComboCode, "SPReturn_GruposESubGrupos_Code", "SPReturn_GruposESubGrupo")
                Set rstCombo = cmdCombo.Execute(, False, adCmdStoredProc)
                With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          CboSubGrupo.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombo = Nothing
                       Set cmdCombo = Nothing
                 End With
                         
       S_Message "Carregando Bancos..."
               Set cmdCombo.ActiveConnection = CnnConexao
                   cmdCombo.CommandText = "Pesquisa_Bancos"
               Set rstCombo = cmdCombo.Execute(, Array(EmpresaID), adCmdStoredProc)
               With rstCombo
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       CboBanco.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstCombo = Nothing
                    Set cmdCombo = Nothing
               End With
                       
        S_EndOFMessage
End Sub

Private Function FControleCheques(argFields As String) As Boolean
        On Error GoTo errGoFControleCheques

        Dim Flag As Boolean
        Let Flag = True
        
        Select Case argFields
               Case "Cliente"
                      If cmbFornecedor.id = 0 Then
                         S_ErroBox "Cliente não informado...", _
                                   "Informe o Cliente", _
                                   "Validação de Campos"
                         Flag = False
                      End If
               
               Case "Grupos"
                      If CboSubGrupo.id = 0 Then
                         S_ErroBox "SubGrupo não informado...", _
                                   "Informe o SUBGRUPO que esta(rá) " & IIf(pFinanceiroOperation, "Recebendo", "Pagando"), _
                                   "Validação de Campos"
                         Flag = False
                      End If
               Case "Documento"
                      If Trim(TxtDocumento.Text) = vbNullString Then
                         S_ErroBox "Documento não informado...", _
                                       "Informe o DOCUMENTO que esta(rá) " & IIf(pFinanceiroOperation, "Recebendo", "Pagando"), _
                                       "Validação de Campos"
                         Flag = False
                      End If
                             Case "Vencimento"
                      With actVencimento
                             If Trim(.Text) = vbNullString Then
                                S_ErroBox "Data de Vencimento não informada...", _
                                              "Informe a Data de VENCIMENTO do documento que esta(rá) " & IIf(pFinanceiroOperation, "Recebendo", "Pagando"), _
                                              "Validação de Campos"
                                Flag = False
                           End If
                    End With
               Case "ValorPago"
                      If CDbl(TxtValorPago.Text) = 0 And actPagamento.Text <> vbNullString Then
                         S_ErroBox "Valor Pago não informado...", _
                                   "Informe o VALOR PAGO que esta(rá) Recebendo", _
                                   "Validação de Campos"
                         Flag = False
                         TxtValorPago.Text = Format(TxtValorPago.Text, cMaskCurrency)
                      End If

               Case "Pagamento"
               Case "Banco"
                    If CboBanco.id = 0 Then
                       S_ErroBox "Não foi informado o banco...", _
                                 "Informe o banco que deseja usar...", _
                                 "Validação de Campos."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case argFields
                    Case "Cliente": cmbFornecedor.SetFocus
                    Case "Grupos": CboSubGrupo.SetFocus
                    Case "Documento": TxtDocumento.SetFocus
                    Case "ValorPago": TxtValorPago.SetFocus
                    Case "Vencimento": actVencimento.SetFocus
                    Case "Pagamento": actPagamento.SetFocus
                    Case "Banco": CboBanco.SetFocus
           End Select
        End If
        FControleCheques = Flag
        
errGoFControleCheques:
        S_EndOFMessage
End Function

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SToNew()
        On Error GoTo errGoSToNew

        Dim Controles As Control
        
        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                        Next
                        cmbFornecedor.id = 0
                        CboSubGrupo.id = 0
                        CboBanco.id = 0
                        actRegistro.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
                        actVencimento.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
                        actPagamento.Text = vbNullString
                        TxtValorPago.Text = 0
                        TxtIDControleCheque.Tag = vbNullString
                        
                        S_ShotCutKeyBaseboard rstControleCheques.AbsolutePosition, rstControleCheques.RecordCount, Me
                        txtStatus.Caption = "A PAGAR"
                        cmbFornecedor.SetFocus
        S_EndOFMessage
        Exit Sub

errGoSToNew:
    S_EndOFMessage
End Sub


Private Sub actPagamento_GotFocus()
        With actPagamento
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actPagamento_KeyPress(KeyAscii As Integer)
        On Error GoTo errGoDataPagamento
        If KeyAscii = vbKeyReturn Then
           If FControleCheques("Pagamento") Then txtCheque.SetFocus
        End If
errGoDataPagamento:
          S_EndOFMessage
End Sub

Private Sub actPagamento_LostFocus()
        actPagamento.BackColor = IniColorLostFocus
End Sub

Private Sub actRegistro_GotFocus()
        With actRegistro
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actRegistro_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actVencimento.SetFocus
End Sub

Private Sub actRegistro_LostFocus()
        actRegistro.BackColor = IniColorLostFocus
End Sub

Private Sub ActVencimento_GotFocus()
        With actVencimento
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActVencimento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FControleCheques("Vencimento") Then actPagamento.SetFocus
        End If
End Sub

Private Sub ActVencimento_LostFocus()
        actVencimento.BackColor = IniColorLostFocus
End Sub

Private Sub cboBanco_GotFocus()
         ' If IniToShowListCombo Then SendKeysA 34, True
End Sub

Private Sub cboBanco_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             If FControleCheques("Banco") Then actRegistro.SetFocus
          End If
End Sub


Private Sub CboBancoDepositado_GotFocus()
     '   If IniToShowListCombo Then SendKeysA 34, True
End Sub

Private Sub CboBancoDepositado_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actRegistro.SetFocus
End Sub

Private Sub cboSubGrupo_GotFocus()
        'If IniToShowListCombo Then SendKeysA 34, True
End Sub

Private Sub cboSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FControleCheques("Grupos") Then CboBanco.SetFocus
        End If
End Sub

Private Sub cmbFornecedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                If FControleCheques("Cliente") Then CboSubGrupo.SetFocus
        End If
End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4
                    SToReport
               Case vbKeyF5
                    If Shift = 1 Then
                       SToSearchNumber
                    Else
                      SToSearch
                    End If
               Case vbKeyF6: SToExclude
               Case vbKeyF7: SToSave
               Case vbKeyF8: SToNew
               Case vbKeyHome: If Shift = 4 Then SToNextRegister
               Case vbKeyEnd: If Shift = 4 Then SToPreviousRegister
               Case vbKeyPageUp: If Shift = 4 Then SToFirstRegister
               Case vbKeyPageDown: If Shift = 4 Then SToLastRegister
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
     
        On Error GoTo errGoForm_Load
        
        S_Message "Iniciando Janela do Controle de Cheques..."
                        S_CenterFormsSon HBSLoc, Me, 800
                        Me.Caption = "Controle de Cheques"
                        S_Windows Me, "Controle de Cheques Emitidos", "Controle de Cheques Emitidos", False, False
                        S_BackColor Me
                        TxtIDControleCheque.BackColor = RGB(192, 223, 239)

                        Show
                         
                        S_Message "Verificar tabelas"
                                    If Not F_ResearchTables("Financeiro_ControleCheques") Then GoTo GoForm_Load
                        
                        S_Message "Carregando os lançamentos..."
                                    Let SqlView = "Select * From Financeiro_ControleCheques " & _
                                                                 "Order by ID_ControleCheques"
                             
                        S_Message "Estabelecendo comunicação com o servidor.."
                                    Set rstControleCheques = CreateObject("ADODB.RecordSet")
                                    Set rstControleCheques.ActiveConnection = CnnConexao
                                       rstControleCheques.Open SqlView, , adOpenKeyset, adCmdTable
                                        
                       SCombos
                       S_ShotCutKeyBaseboard rstControleCheques.AbsolutePosition, rstControleCheques.RecordCount, Me
                       actRegistro.Text = Date
                       cmbFornecedor.SetFocus
                        
        S_EndOFMessage
        Exit Sub
        
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
        
GoForm_Load:
           S_ErroBox "Tabela não foi localizada no banco de dados atual.", _
                         "Foi verificado a falta de uma tabela.  Solicite o auxilio do seu suporte e/ou restaure o backup", _
                         "Validação de banco de dados."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
           On Error Resume Next
           rstControleCheques.Close
           Set rstControleCheques = Nothing
           S_EndOFMessage
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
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


Private Sub txtCheque_GotFocus()
        With txtCheque
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCheque_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtDocumento.SetFocus
End Sub

Private Sub txtCheque_LostFocus()
        txtCheque.BackColor = IniColorLostFocus
End Sub

Private Sub txtDocumento_GotFocus()
        With TxtDocumento
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDocumento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FControleCheques("Documento") Then TxtValorPago.SetFocus
        End If
End Sub

Private Sub txtDocumento_LostFocus()
        TxtDocumento.BackColor = IniColorLostFocus
End Sub

Private Sub txtAutomatico_Change()
        With txtAutomatico
               If Trim(.Text) = vbNullString Then Exit Sub
               With rstControleCheques
               If .RecordCount > 0 Then .MoveLast: .MoveFirst
                  .Find "ID_ControleCheques =" & txtAutomatico.Text
                  If Not .EOF Then SToLoad
               End With
        End With
End Sub

Private Sub txtHistorico_GotFocus()
        With txtHistorico
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtHistorico_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave
End Sub

Private Sub txtHistorico_LostFocus()
        txtHistorico.BackColor = IniColorLostFocus
End Sub


Private Sub txtValorPago_Change()
       If Not IsNumeric(TxtValorPago.Text) Then TxtValorPago.Text = 0
End Sub

Private Sub txtValorPago_GotFocus()
        With TxtValorPago
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorPago_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If TxtValorPago.Text = vbNullString Then TxtValorPago.Text = "0,00"
            TxtValorPago.Text = Format(TxtValorPago.Text, cMaskCurrency)
            If FControleCheques("ValorPago") Then txtHistorico.SetFocus
        End If
End Sub

Private Sub txtValorPago_LostFocus()
        TxtValorPago.BackColor = IniColorLostFocus
End Sub




