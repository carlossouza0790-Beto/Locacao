VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FinanceiroFinanceiro 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Financeiro"
   ClientHeight    =   8355
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   15465
   Icon            =   "Financeiro_Financeiro.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8355
   ScaleWidth      =   15465
   Begin VB.TextBox txtAutomaticoParcial 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   -960
      MaxLength       =   12
      TabIndex        =   62
      ToolTipText     =   "Valor da Receita"
      Top             =   2160
      Visible         =   0   'False
      Width           =   1740
   End
   Begin VB.Timer TimerPropaganda 
      Left            =   7680
      Top             =   0
   End
   Begin VB.TextBox txtAutomaticoGrade 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   -840
      MaxLength       =   12
      TabIndex        =   41
      ToolTipText     =   "Valor da Receita"
      Top             =   1440
      Visible         =   0   'False
      Width           =   1740
   End
   Begin VB.Frame FrameLancamentoParcial 
      Height          =   5655
      Left            =   2760
      TabIndex        =   121
      Top             =   8500
      Visible         =   0   'False
      Width           =   10455
      Begin VB.Frame FrameContasParceladas 
         Height          =   3615
         Left            =   360
         TabIndex        =   122
         Top             =   960
         Width           =   9855
         Begin VB.TextBox txtValorTotal 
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
            Left            =   3600
            TabIndex        =   130
            Text            =   "0,00"
            Top             =   3045
            Width           =   1575
         End
         Begin VB.CommandButton CommandParcelamento 
            Caption         =   "&Gravar"
            Height          =   495
            Index           =   0
            Left            =   8280
            TabIndex        =   129
            Top             =   240
            Width           =   1455
         End
         Begin VB.CommandButton CommandParcelamento 
            Caption         =   "&Excluir"
            Height          =   495
            Index           =   1
            Left            =   8280
            TabIndex        =   128
            Top             =   840
            Width           =   1455
         End
         Begin VB.CommandButton CommandParcelamento 
            Caption         =   "<< &Voltar"
            Height          =   495
            Index           =   2
            Left            =   8280
            TabIndex        =   127
            Top             =   1440
            Width           =   1455
         End
         Begin VB.TextBox txtTotalPago 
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
            Left            =   6600
            TabIndex        =   126
            Text            =   "0,00"
            Top             =   3045
            Width           =   1575
         End
         Begin VB.CommandButton CommandParcelamento 
            Caption         =   " &Recibo"
            Height          =   495
            Index           =   3
            Left            =   8280
            TabIndex        =   124
            Top             =   2040
            Width           =   1455
         End
         Begin rdActiveDate.ActiveDate ActiveDateParcelamento 
            Height          =   315
            Left            =   2640
            TabIndex        =   123
            Top             =   1560
            Visible         =   0   'False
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
         Begin SimpleCombo.Combo ComboFormaDePagamento 
            Height          =   315
            Left            =   1200
            TabIndex        =   125
            Top             =   1320
            Visible         =   0   'False
            Width           =   855
            _ExtentX        =   1508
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
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridParcelamento 
            Height          =   2535
            Left            =   120
            TabIndex        =   131
            Top             =   240
            Width           =   8055
            _ExtentX        =   14208
            _ExtentY        =   4471
            _Version        =   393216
            FixedCols       =   0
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
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin VB.Label LabelContasParceladas 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Total Pago:"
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
            Index           =   0
            Left            =   5400
            TabIndex        =   133
            Top             =   3120
            Width           =   1050
         End
         Begin VB.Label LabelContasParceladas 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Total:"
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
            Index           =   1
            Left            =   2520
            TabIndex        =   132
            Top             =   3120
            Width           =   1035
         End
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Lançamentos Parciais"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0C0C0&
         Height          =   435
         Index           =   0
         Left            =   0
         TabIndex        =   134
         Top             =   360
         Width           =   11400
      End
   End
   Begin VB.Frame FrameFinancas 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000001&
      Height          =   9015
      Index           =   0
      Left            =   0
      TabIndex        =   20
      Top             =   -135
      Visible         =   0   'False
      Width           =   15435
      Begin VB.PictureBox PicturePainel 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   7575
         Index           =   0
         Left            =   13800
         ScaleHeight     =   7575
         ScaleWidth      =   1455
         TabIndex        =   91
         Top             =   240
         Width           =   1455
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   2
            Left            =   750
            TabIndex        =   92
            ToolTipText     =   "Ir para o próximo Lançamento."
            Top             =   600
            Width           =   735
            _ExtentX        =   1296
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
            Picture         =   "Financeiro_Financeiro.frx":030A
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   3
            Left            =   720
            TabIndex        =   93
            ToolTipText     =   "Ir para a último Lançamento."
            Top             =   0
            Width           =   735
            _ExtentX        =   1296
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
            Picture         =   "Financeiro_Financeiro.frx":04E2
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   4
            Left            =   0
            TabIndex        =   94
            ToolTipText     =   "Relatórios"
            Top             =   1200
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   1085
            Caption         =   "Relatorios"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":06EB
            BackColor       =   14215660
            ForeColor       =   15202555
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   5
            Left            =   0
            TabIndex        =   95
            ToolTipText     =   "Pesquisa"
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
            Picture         =   "Financeiro_Financeiro.frx":08E8
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   6
            Left            =   0
            TabIndex        =   96
            ToolTipText     =   "Excluir Lançamento."
            Top             =   2640
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   1085
            Caption         =   "Cancelar"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":0AF1
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   7
            Left            =   0
            TabIndex        =   97
            ToolTipText     =   "Gravar ou Alterar um Lançamento."
            Top             =   3360
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   1085
            Caption         =   "Gravar   "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":0CD8
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   8
            Left            =   0
            TabIndex        =   98
            ToolTipText     =   "Incluir um  novo Lançamento"
            Top             =   4080
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   1085
            Caption         =   "Novo      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":0E63
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   9
            Left            =   0
            TabIndex        =   99
            ToolTipText     =   "Mostra os feriados..."
            Top             =   4080
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   1085
            Caption         =   "Feriados"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":0FFD
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   0
            Left            =   0
            TabIndex        =   100
            ToolTipText     =   "Ir para o primeiro Lançamento."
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
            Picture         =   "Financeiro_Financeiro.frx":18D7
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   1
            Left            =   0
            TabIndex        =   101
            ToolTipText     =   "Voltar para o Lançamento anterior."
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
            Picture         =   "Financeiro_Financeiro.frx":1AE3
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   10
            Left            =   0
            TabIndex        =   102
            ToolTipText     =   "Sair do Lançamento."
            Top             =   6960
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
            Picture         =   "Financeiro_Financeiro.frx":1CBD
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   11
            Left            =   0
            TabIndex        =   103
            ToolTipText     =   "Imprimir Recibo"
            Top             =   5520
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   1085
            Caption         =   "Recibo    "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":1EB4
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   12
            Left            =   0
            TabIndex        =   104
            ToolTipText     =   "Volta ao Calendario..."
            Top             =   4800
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   1085
            Caption         =   "Calendario"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":20B4
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   13
            Left            =   0
            TabIndex        =   138
            ToolTipText     =   "Clonar Lançamento"
            Top             =   6240
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   1085
            Caption         =   "Clonar   "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":22C8
            BackColor       =   14215660
         End
      End
      Begin VB.Frame FrameFinancas 
         Caption         =   "Despesas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   5175
         Index           =   1
         Left            =   120
         TabIndex        =   28
         Top             =   240
         Width           =   9315
         Begin VB.CommandButton cmdPesquisar 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   7440
            Picture         =   "Financeiro_Financeiro.frx":24B1
            Style           =   1  'Graphical
            TabIndex        =   139
            Top             =   840
            Width           =   375
         End
         Begin VB.TextBox txtPedido 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   8160
            MaxLength       =   12
            TabIndex        =   119
            ToolTipText     =   "Valor da Receita"
            Top             =   2280
            Visible         =   0   'False
            Width           =   1020
         End
         Begin VB.TextBox TxtNotaFiscal 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   7920
            MaxLength       =   10
            TabIndex        =   90
            ToolTipText     =   "Nota Fiscal"
            Top             =   1260
            Width           =   1215
         End
         Begin VB.TextBox txtRefazerParcelamento 
            Height          =   285
            Left            =   3600
            TabIndex        =   61
            Text            =   "Text1"
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.CheckBox cheLancarBaixando 
            Caption         =   "Lançar &Baixando ?"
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
            Left            =   4080
            TabIndex        =   60
            Top             =   480
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.CommandButton CommandFinancas 
            Caption         =   "&Agendar Lançamento"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   1
            Left            =   1680
            TabIndex        =   56
            ToolTipText     =   "Calcula a següência de replicação à aplicar."
            Top             =   600
            Visible         =   0   'False
            Width           =   2415
         End
         Begin VB.TextBox txtTotal 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   12
            TabIndex        =   9
            ToolTipText     =   "Valor da Receita"
            Top             =   4800
            Width           =   1740
         End
         Begin VB.TextBox txtObjeto 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   1680
            MaxLength       =   100
            TabIndex        =   6
            ToolTipText     =   "Objeto da Receita"
            Top             =   3440
            Width           =   7455
         End
         Begin VB.CommandButton CommandFinancas 
            BackColor       =   &H8000000D&
            Caption         =   "&P"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   14
            Left            =   3435
            MaskColor       =   &H00808080&
            TabIndex        =   43
            ToolTipText     =   "Mostra todos os pagamentos parciais efetuados."
            Top             =   4305
            Width           =   255
         End
         Begin VB.TextBox txtParcial 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   12
            TabIndex        =   8
            ToolTipText     =   "Valor da Receita"
            Top             =   4305
            Width           =   1740
         End
         Begin rdActiveDate.ActiveDate actVencimento 
            Height          =   315
            Left            =   1680
            TabIndex        =   4
            Top             =   2560
            Width           =   1425
            _ExtentX        =   2514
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
         Begin rdActiveDate.ActiveDate actPrevisao 
            Height          =   315
            Left            =   1680
            TabIndex        =   5
            Top             =   3000
            Width           =   1425
            _ExtentX        =   2514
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
            Left            =   1680
            TabIndex        =   3
            Top             =   2100
            Width           =   1425
            _ExtentX        =   2514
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
         Begin VB.TextBox txtIDFinancas 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0C0C0&
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   315
            Left            =   1680
            MaxLength       =   12
            TabIndex        =   36
            ToolTipText     =   "Valor da Receita"
            Top             =   360
            Width           =   1380
         End
         Begin VB.TextBox txtDocumento 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   4560
            MaxLength       =   35
            TabIndex        =   1
            ToolTipText     =   "Documento da Despesa"
            Top             =   1260
            Width           =   1335
         End
         Begin VB.TextBox txtValor 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1680
            MaxLength       =   12
            TabIndex        =   7
            ToolTipText     =   "Valor da Receita"
            Top             =   3840
            Width           =   1740
         End
         Begin SimpleCombo.Combo comEstabelecimento 
            Height          =   315
            Left            =   1680
            TabIndex        =   0
            Top             =   840
            Width           =   5775
            _ExtentX        =   10186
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
         Begin SimpleCombo.Combo comSubGrupo 
            Height          =   315
            Left            =   1680
            TabIndex        =   2
            Top             =   1680
            Width           =   7455
            _ExtentX        =   13150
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
         Begin SimpleCombo.Combo ComTipoDocumento 
            Height          =   315
            Left            =   1695
            TabIndex        =   63
            Top             =   1260
            Width           =   1575
            _ExtentX        =   2778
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
            Left            =   7920
            TabIndex        =   80
            ToolTipText     =   "Relatórios"
            Top             =   840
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
         Begin mccommandv102.mcroundbutton mcroundbuttonOperacao 
            Height          =   315
            Index           =   1
            Left            =   6840
            TabIndex        =   81
            ToolTipText     =   "Replicar o Lançamento"
            Top             =   4200
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            Caption         =   "R&eplicar Lançamento"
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
         Begin mccommandv102.mcroundbutton mcroundbuttonOperacao 
            Height          =   495
            Index           =   2
            Left            =   6840
            TabIndex        =   82
            ToolTipText     =   "Pagamento Parcial"
            Top             =   4560
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   873
            Caption         =   "P&arcial"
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
         Begin rdActiveDate.ActiveDate ActDataProtesto 
            Height          =   315
            Left            =   7560
            TabIndex        =   117
            Top             =   3000
            Width           =   1545
            _ExtentX        =   2725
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
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Protestado em:"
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
            Index           =   15
            Left            =   6120
            TabIndex        =   118
            Top             =   3000
            Width           =   1365
         End
         Begin VB.Label lbl_Docmto 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Nota Fiscal:"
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
            Index           =   1
            Left            =   6735
            TabIndex        =   89
            Top             =   1320
            Width           =   1065
         End
         Begin VB.Label TxtStatus 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   435
            Left            =   6720
            TabIndex        =   65
            Top             =   240
            Width           =   1725
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo Doc:"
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
            Index           =   12
            Left            =   720
            TabIndex        =   64
            Top             =   1260
            Width           =   885
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Total R$:"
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
            Index           =   17
            Left            =   795
            TabIndex        =   46
            Top             =   4800
            Width           =   810
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Objeto:"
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
            Index           =   11
            Left            =   960
            TabIndex        =   45
            Top             =   3440
            Width           =   645
         End
         Begin VB.Label LabelStatus 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "a Pagar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Index           =   0
            Left            =   6840
            TabIndex        =   44
            Top             =   360
            Width           =   1305
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Parcial R$:"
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
            Index           =   14
            Left            =   630
            TabIndex        =   42
            Top             =   4305
            Width           =   975
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Vcto. Nota:"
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
            Index           =   6
            Left            =   630
            TabIndex        =   38
            Top             =   3000
            Width           =   975
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Lançamento:"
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
            Index           =   1
            Left            =   270
            TabIndex        =   35
            Top             =   435
            Width           =   1335
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Estabelecimento:"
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
            Index           =   0
            Left            =   45
            TabIndex        =   34
            Top             =   840
            Width           =   1560
         End
         Begin VB.Label lbl_Docmto 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Docto:"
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
            Index           =   0
            Left            =   3900
            TabIndex        =   33
            Top             =   1260
            Width           =   585
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Sub-Grupo:"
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
            Index           =   2
            Left            =   585
            TabIndex        =   32
            Top             =   1680
            Width           =   1020
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Registro:"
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
            Index           =   3
            Left            =   795
            TabIndex        =   31
            Top             =   2100
            Width           =   810
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Vencimento:"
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
            Index           =   4
            Left            =   495
            TabIndex        =   30
            Top             =   2560
            Width           =   1110
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Valor R$:"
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
            Index           =   5
            Left            =   780
            TabIndex        =   29
            Top             =   3840
            Width           =   825
         End
      End
      Begin VB.OptionButton OptionButtonFinancas 
         Caption         =   "&Do dia (p/ data)"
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
         Index           =   4
         Left            =   9480
         MaskColor       =   &H00404040&
         TabIndex        =   55
         Top             =   1200
         Value           =   -1  'True
         Width           =   1995
      End
      Begin VB.OptionButton OptionButtonFinancas 
         Caption         =   "&Todas"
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
         Index           =   0
         Left            =   9480
         MaskColor       =   &H00404040&
         TabIndex        =   52
         Top             =   240
         Width           =   1995
      End
      Begin VB.OptionButton OptionButtonFinancas 
         Caption         =   "&Vencidas"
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
         Index           =   1
         Left            =   9480
         MaskColor       =   &H00404040&
         TabIndex        =   51
         Top             =   480
         Width           =   1995
      End
      Begin VB.OptionButton OptionButtonFinancas 
         Caption         =   "A Ve&ncer"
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
         Index           =   2
         Left            =   9480
         MaskColor       =   &H00404040&
         TabIndex        =   50
         Top             =   720
         Width           =   1995
      End
      Begin VB.OptionButton OptionButtonFinancas 
         Caption         =   "&Em Aberto"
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
         Index           =   3
         Left            =   9480
         MaskColor       =   &H00404040&
         TabIndex        =   49
         Top             =   960
         Width           =   1995
      End
      Begin TabDlg.SSTab SSTabFinancas 
         Height          =   6135
         Left            =   9480
         TabIndex        =   47
         Top             =   1560
         Width           =   4125
         _ExtentX        =   7276
         _ExtentY        =   10821
         _Version        =   393216
         TabOrientation  =   1
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   706
         BackColor       =   -2147483636
         ForeColor       =   8421504
         TabCaption(0)   =   "Pelo Vencimento"
         TabPicture(0)   =   "Financeiro_Financeiro.frx":41AB
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "MSHFlexGridPeloVencimento"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Pela Previsão"
         TabPicture(1)   =   "Financeiro_Financeiro.frx":41C7
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "MSHFlexGridPelaPrevisao"
         Tab(1).ControlCount=   1
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPeloVencimento 
            Height          =   5655
            Left            =   0
            TabIndex        =   48
            Top             =   0
            Width           =   4095
            _ExtentX        =   7223
            _ExtentY        =   9975
            _Version        =   393216
            FixedCols       =   0
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPelaPrevisao 
            Height          =   5655
            Left            =   -75000
            TabIndex        =   54
            Top             =   0
            Width           =   4095
            _ExtentX        =   7223
            _ExtentY        =   9975
            _Version        =   393216
            FixedCols       =   0
            BackColorBkg    =   14737632
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
      End
      Begin rdActiveDate.ActiveDate actDataAtual 
         Height          =   315
         Left            =   11475
         TabIndex        =   53
         Top             =   1200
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
      Begin VB.Frame FrameFinancas 
         Caption         =   "Replicação"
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
         Height          =   2415
         Index           =   5
         Left            =   120
         TabIndex        =   66
         Top             =   5400
         Visible         =   0   'False
         Width           =   9315
         Begin VB.OptionButton OptVencimento 
            Caption         =   "Vencimento Variavel"
            ForeColor       =   &H00404040&
            Height          =   255
            Index           =   1
            Left            =   6960
            TabIndex        =   137
            Top             =   840
            Width           =   2055
         End
         Begin VB.OptionButton OptVencimento 
            Caption         =   "Vencimento  Fixo"
            ForeColor       =   &H00404040&
            Height          =   255
            Index           =   0
            Left            =   6960
            TabIndex        =   136
            Top             =   600
            Value           =   -1  'True
            Width           =   1575
         End
         Begin VB.ComboBox ComboReplicar 
            Height          =   315
            Left            =   8520
            Style           =   2  'Dropdown List
            TabIndex        =   67
            Top             =   240
            Width           =   615
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridReplicar 
            Height          =   2055
            Left            =   120
            TabIndex        =   68
            Top             =   240
            Width           =   6375
            _ExtentX        =   11245
            _ExtentY        =   3625
            _Version        =   393216
            FixedCols       =   0
            BackColorBkg    =   14737632
            Appearance      =   0
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonOperacao 
            Height          =   315
            Index           =   6
            Left            =   6720
            TabIndex        =   86
            ToolTipText     =   "Relatórios"
            Top             =   1080
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            Caption         =   "<< &Replicar"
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
         Begin mccommandv102.mcroundbutton mcroundbuttonOperacao 
            Height          =   315
            Index           =   7
            Left            =   6720
            TabIndex        =   87
            ToolTipText     =   "Relatórios"
            Top             =   1440
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            Caption         =   "&Gravar"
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
         Begin mccommandv102.mcroundbutton mcroundbuttonOperacao 
            Height          =   315
            Index           =   8
            Left            =   6720
            TabIndex        =   88
            ToolTipText     =   "Relatórios"
            Top             =   1800
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            Caption         =   "&Cancelar"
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
         Begin VB.Label lbl_Docmto 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Quantas vezes ?"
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
            Index           =   2
            Left            =   6915
            TabIndex        =   69
            Top             =   240
            Width           =   1485
         End
      End
      Begin VB.Frame FrameFinancas 
         Height          =   2415
         Index           =   2
         Left            =   120
         TabIndex        =   23
         Top             =   5400
         Width           =   9315
         Begin rdActiveDate.ActiveDate actPagamento 
            Height          =   315
            Left            =   1620
            TabIndex        =   10
            Top             =   240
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
         Begin VB.TextBox txtValorPago 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   4740
            MaxLength       =   12
            TabIndex        =   12
            ToolTipText     =   "Valor da Receita"
            Top             =   720
            Width           =   2100
         End
         Begin SimpleCombo.Combo comBancos 
            Height          =   315
            Left            =   4725
            TabIndex        =   11
            Top             =   240
            Width           =   2895
            _ExtentX        =   5106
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
            Index           =   4
            Left            =   7920
            TabIndex        =   84
            ToolTipText     =   "Relatórios"
            Top             =   240
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            Caption         =   "&Cancelar"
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
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonOperacao 
            Height          =   315
            Index           =   5
            Left            =   7920
            TabIndex        =   85
            ToolTipText     =   "Relatórios"
            Top             =   600
            Visible         =   0   'False
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            Caption         =   "&Recibo"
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
         End
         Begin SimpleCombo.Combo ComFormaPagamento 
            Height          =   315
            Left            =   1620
            TabIndex        =   120
            Top             =   600
            Width           =   1935
            _ExtentX        =   3413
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
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Pagamento:"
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
            Index           =   8
            Left            =   450
            TabIndex        =   27
            Top             =   285
            Width           =   1095
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Rec./Pago em"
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
            Index           =   10
            Left            =   240
            TabIndex        =   26
            Top             =   600
            Width           =   1305
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Banco:"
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
            Height          =   360
            Index           =   9
            Left            =   4035
            TabIndex        =   25
            Top             =   270
            Width           =   630
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Valor R$:"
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
            Index           =   7
            Left            =   3840
            TabIndex        =   24
            Top             =   720
            Width           =   825
         End
      End
      Begin VB.Frame FrameFinancas 
         Caption         =   "Lançamentos Parciais."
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
         Height          =   2415
         Index           =   7
         Left            =   120
         TabIndex        =   70
         Top             =   6960
         Visible         =   0   'False
         Width           =   9315
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridLancamentosParciais 
            Height          =   2055
            Left            =   120
            TabIndex        =   71
            Top             =   240
            Width           =   7755
            _ExtentX        =   13679
            _ExtentY        =   3625
            _Version        =   393216
            FixedCols       =   0
            BackColorBkg    =   14737632
            Appearance      =   0
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonOperacao 
            Height          =   315
            Index           =   3
            Left            =   7920
            TabIndex        =   83
            ToolTipText     =   "Relatórios"
            Top             =   240
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            Caption         =   "<< &Voltar"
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
         End
      End
      Begin mccommandv102.mcroundbutton McroundbuttonRodape 
         Height          =   495
         Left            =   13440
         TabIndex        =   135
         Top             =   7920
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
         Picture         =   "Financeiro_Financeiro.frx":41E3
         BackColor       =   16761024
         ForeColor       =   16764879
      End
      Begin VB.Line Line2 
         X1              =   13680
         X2              =   13680
         Y1              =   120
         Y2              =   7680
      End
      Begin VB.Label TxtID 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1470
         TabIndex        =   22
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label TxtDolar 
         Alignment       =   1  'Right Justify
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "#.##0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   6810
         TabIndex        =   21
         ToolTipText     =   "Valor da Receita em Dólares"
         Top             =   2205
         Width           =   1650
      End
   End
   Begin VB.Frame FrameFinancas 
      Height          =   8415
      Index           =   3
      Left            =   -120
      TabIndex        =   13
      Top             =   0
      Width           =   15615
      Begin VB.OptionButton OptionButtonCalendario 
         Caption         =   "pela &Previsão"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000002&
         Height          =   240
         Index           =   1
         Left            =   11640
         TabIndex        =   59
         Top             =   4155
         Visible         =   0   'False
         Width           =   2115
      End
      Begin VB.OptionButton OptionButtonCalendario 
         Caption         =   "pelo &Vencimento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000002&
         Height          =   240
         Index           =   0
         Left            =   11640
         TabIndex        =   58
         Top             =   3915
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   2115
      End
      Begin VB.PictureBox PictureBgg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   5160
         ScaleHeight     =   315
         ScaleWidth      =   195
         TabIndex        =   37
         Top             =   3720
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   5160
         ScaleHeight     =   315
         ScaleWidth      =   195
         TabIndex        =   19
         Top             =   600
         Visible         =   0   'False
         Width           =   255
      End
      Begin MSComctlLib.ListView ListViewHoje 
         Height          =   2800
         Left            =   5115
         TabIndex        =   16
         Top             =   940
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   4921
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         AllowReorder    =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   16777215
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
         NumItems        =   0
      End
      Begin MSComCtl2.MonthView MonthViewContas 
         Height          =   7590
         Left            =   60
         TabIndex        =   15
         Top             =   120
         Width           =   4950
         _ExtentX        =   8731
         _ExtentY        =   13388
         _Version        =   393216
         ForeColor       =   0
         BackColor       =   -2147483633
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MonthRows       =   2
         MonthBackColor  =   14737632
         StartOfWeek     =   174915585
         TitleForeColor  =   4210752
         TrailingForeColor=   12632064
         CurrentDate     =   38610
      End
      Begin MSComctlLib.ListView ListViewAmanha 
         Height          =   3140
         Left            =   5115
         TabIndex        =   18
         Top             =   4560
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   5530
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         AllowReorder    =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   16777215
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
         NumItems        =   0
      End
      Begin VB.PictureBox PicturePainel 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   6855
         Index           =   1
         Left            =   13800
         ScaleHeight     =   6855
         ScaleWidth      =   1695
         TabIndex        =   105
         Top             =   240
         Width           =   1695
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   18
            Left            =   1080
            TabIndex        =   106
            ToolTipText     =   "Ir para o próximo Orçamento."
            Top             =   480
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
            Picture         =   "Financeiro_Financeiro.frx":43CC
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   19
            Left            =   1080
            TabIndex        =   107
            ToolTipText     =   "Ir para a último Orçamento."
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
            Picture         =   "Financeiro_Financeiro.frx":45A4
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   22
            Left            =   0
            TabIndex        =   108
            ToolTipText     =   "Mostra todos os lançamentos efetuados."
            Top             =   1080
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   1085
            Caption         =   "Lançtos     "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":47AD
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   23
            Left            =   0
            TabIndex        =   109
            ToolTipText     =   "Mostra todas as recebidas."
            Top             =   1920
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   1085
            Caption         =   "Recebidas"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":499A
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   24
            Left            =   0
            TabIndex        =   110
            ToolTipText     =   "Mostra todas a receber"
            Top             =   2760
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   1085
            Caption         =   "A Receber"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":4B83
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   26
            Left            =   0
            TabIndex        =   111
            ToolTipText     =   "Ir para o primeiro Orçamento."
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
            Picture         =   "Financeiro_Financeiro.frx":4D86
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   27
            Left            =   0
            TabIndex        =   112
            ToolTipText     =   "Voltar para o Orçamento anterior."
            Top             =   480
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
            Picture         =   "Financeiro_Financeiro.frx":4F92
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   28
            Left            =   0
            TabIndex        =   113
            ToolTipText     =   "Sair do Contas a Receber"
            Top             =   5280
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   1085
            Caption         =   "Sair          "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":516C
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   16
            Left            =   0
            TabIndex        =   114
            ToolTipText     =   "Calendario."
            Top             =   2760
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   1085
            Caption         =   "Calendario   "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":535E
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   25
            Left            =   0
            TabIndex        =   115
            ToolTipText     =   "Permite dar entrada a novos lançamentos."
            Top             =   4440
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   1085
            Caption         =   "Novo         "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Financeiro_Financeiro.frx":5572
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   17
            Left            =   0
            TabIndex        =   116
            ToolTipText     =   "Relatórios"
            Top             =   3600
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   1085
            Caption         =   "Relatorios   "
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
            Picture         =   "Financeiro_Financeiro.frx":5757
            BackColor       =   14215660
            ForeColor       =   15202555
         End
      End
      Begin VB.Label LabelStatus 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "A Pagar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   300
         Index           =   1
         Left            =   12360
         TabIndex        =   57
         Top             =   240
         Width           =   975
      End
      Begin VB.Label LabelTotalAmanha 
         Alignment       =   1  'Right Justify
         Caption         =   "0,00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   570
         Left            =   8640
         TabIndex        =   40
         Top             =   3885
         Width           =   2895
      End
      Begin VB.Label LabelTotalHoje 
         Alignment       =   1  'Right Justify
         Caption         =   "0,00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   570
         Left            =   8640
         TabIndex        =   39
         Top             =   165
         Width           =   2895
      End
      Begin VB.Label LabelAmanha 
         Caption         =   " Amanhã:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   555
         Left            =   4980
         TabIndex        =   17
         Top             =   3885
         Width           =   3015
      End
      Begin VB.Label LabelHoje 
         Caption         =   " Hoje:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   570
         Left            =   4980
         TabIndex        =   14
         Top             =   165
         Width           =   3015
      End
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   14880
      Y1              =   7800
      Y2              =   7800
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   5
      Left            =   9660
      Picture         =   "Financeiro_Financeiro.frx":5954
      Stretch         =   -1  'True
      Top             =   7920
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Esc_Sair"
      Height          =   195
      Index           =   5
      Left            =   10020
      TabIndex        =   79
      ToolTipText     =   "Encerra a janela de lançamento."
      Top             =   7920
      Width           =   630
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   4
      Left            =   8460
      Picture         =   "Financeiro_Financeiro.frx":5D96
      Stretch         =   -1  'True
      Top             =   7920
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F8_Novo"
      Height          =   195
      Index           =   4
      Left            =   8820
      TabIndex        =   78
      ToolTipText     =   "Limpa as campos para um novo lançamento."
      Top             =   7920
      Width           =   660
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   3
      Left            =   7260
      Picture         =   "Financeiro_Financeiro.frx":C02C
      Stretch         =   -1  'True
      Top             =   7920
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F7_Gravar"
      Height          =   195
      Index           =   3
      Left            =   7620
      TabIndex        =   77
      ToolTipText     =   "Grava ou Altera um lançamento."
      Top             =   7920
      Width           =   750
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   2
      Left            =   6060
      Picture         =   "Financeiro_Financeiro.frx":C46E
      Stretch         =   -1  'True
      Top             =   7920
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F6_Excluir"
      Height          =   195
      Index           =   2
      Left            =   6420
      TabIndex        =   76
      ToolTipText     =   "Exclui um Lançamento."
      Top             =   7920
      Width           =   735
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   1
      Left            =   2820
      Picture         =   "Financeiro_Financeiro.frx":E598
      Stretch         =   -1  'True
      Top             =   7920
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F5_Pesquisa"
      Height          =   195
      Index           =   1
      Left            =   3180
      TabIndex        =   75
      ToolTipText     =   "Abre a janela de pesquisa."
      Top             =   7920
      Width           =   915
   End
   Begin VB.Image ImageShotCut 
      Height          =   480
      Index           =   0
      Left            =   1440
      Picture         =   "Financeiro_Financeiro.frx":F3DA
      Top             =   7920
      Width           =   480
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F4_Relatórios"
      Height          =   195
      Index           =   0
      Left            =   1740
      TabIndex        =   74
      ToolTipText     =   "Abre as opçõe de relatórios."
      Top             =   7920
      Width           =   975
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   6
      Left            =   4200
      Picture         =   "Financeiro_Financeiro.frx":14FEC
      Stretch         =   -1  'True
      Top             =   7920
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Shift + F5_Pesquisa"
      Height          =   195
      Index           =   6
      Left            =   4560
      TabIndex        =   73
      ToolTipText     =   "Procura somente pelo número do lançamento."
      Top             =   7920
      Width           =   1410
   End
   Begin VB.Image ImageShotCut 
      Height          =   480
      Index           =   8
      Left            =   120
      Picture         =   "Financeiro_Financeiro.frx":15E2E
      Top             =   7920
      Width           =   480
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F2_Cadastro"
      Height          =   195
      Index           =   8
      Left            =   420
      TabIndex        =   72
      ToolTipText     =   "Abre a janela de cadastro do campo."
      Top             =   7920
      Width           =   900
   End
End
Attribute VB_Name = "FinanceiroFinanceiro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstContas As New ADODB.Recordset
Dim rstContasHoje As New ADODB.Recordset
Dim rstContasAmanha As New ADODB.Recordset
Dim rstLancamento As New ADODB.Recordset
Dim rstEstabelecimento As New ADODB.Recordset
Dim rstParcelamento As New ADODB.Recordset
Dim SqlViewContas As String
Dim SqlViewContasHoje As String
Dim SqlViewContasAmanha As String
Dim SqlViewLancamentos As String
Dim LiContasHojeID As ListItem
Dim LiContasAmanhaID As ListItem
Dim LiLancamentoID As ListItem
Dim DataAtual As Date
Dim lSave As Boolean
Dim FlagCalendario As Boolean
Dim FlagReplicarON As Boolean
Dim FlagPrecisaSalvar As Boolean
Dim AncoraObjeto As Integer
Dim IDEstabelecimento As Long
Dim ValorLancto As Double
Dim Colunas As Integer
Dim CountCores As Integer
Dim X As Integer


Private Sub SClonarLancamento()
        If txtIDFinancas.Text = "" Then
               S_ErroBox "Para copiar uma Lançamento, é necessário ter um já gravado na tela.", "Pesquise o Lançamento que Deseja copiar.", "Validação de Dados"
               Exit Sub
        End If
        
        If MsgBox("Deseja Realmente clonar esse Lançamento?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Solicitação de Copia de Lançamento") = vbNo Then GoTo GoSToSaveCopia
        
        Dim axID_Estabelecimento, axID_SubGrupo, axID_TipoDocumento, AxID_FormaPagamento, AxID_Banco As Integer
        Dim axDocumento, axNotaFiscal, axRegistro, axVencimento, axDataProtesto, axPrevisao, axObjeto As String
        Dim axValor As Double
        
        axID_Estabelecimento = comEstabelecimento.id
        axID_SubGrupo = comSubGrupo.id
        axID_TipoDocumento = ComTipoDocumento.id
        AxID_FormaPagamento = ComFormaPagamento.id
        AxID_Banco = comBancos.id
        axDocumento = txtDocumento.Text
        axNotaFiscal = TxtNotaFiscal.Text
        axRegistro = actRegistro.Text
        axVencimento = actVencimento.Text
        axDataProtesto = ActDataProtesto.Text
        axPrevisao = actPrevisao.Text
        axObjeto = txtObjeto.Text
        axValor = Format(txtValor.Text, cMaskCurrency)
                
        SToNew
        
        comEstabelecimento.id = axID_Estabelecimento
        comSubGrupo.id = axID_SubGrupo
        ComTipoDocumento.id = axID_TipoDocumento
        txtDocumento.Text = axDocumento
         TxtNotaFiscal.Text = axNotaFiscal
        actRegistro.Text = axRegistro
        actVencimento.Text = axVencimento
        ActDataProtesto.Text = axDataProtesto
        actPrevisao.Text = axPrevisao
         txtObjeto.Text = axObjeto
        txtValor.Text = Format(axValor, cMaskCurrency)
        txtTotal.Text = Format(axValor, cMaskCurrency)
        ComFormaPagamento.id = AxID_FormaPagamento
        comBancos.id = AxID_Banco
        
        comEstabelecimento.SetFocus
GoSToSaveCopia:
        S_EndOFMessage
End Sub

Private Sub SToCadastro()
        Dim CadastrarEstabelecimento As String
        Dim rstCadastro As New ADODB.Recordset
        Dim ProximoCodigo As String
        Dim IDAdicao As Integer
        
        Let ProximoCodigo = F_NextCode(IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor"), "Codigo")
        CadastrarEstabelecimento = InputBox("Informe o nome do " & IIf(pFinanceiroOperation, "Cliente", "Fornecedor") & " que deseja Adicionar. " & vbCrLf & vbCrLf & _
                                            "Obs.: Para complementar os dados do " & IIf(pFinanceiroOperation, "Cliente", "Fornecedor") & " adicionado, vá ao Cadastro de " & IIf(pFinanceiroOperation, "Clientes", "Fornecedores") & ".", _
                                            "Adição Rápida de " & IIf(pFinanceiroOperation, "Clientes", "Fornecedores"))
        If Trim(CadastrarEstabelecimento) <> vbNullString Then
            If pFinanceiroOperation Then
               rstCadastro.Open "Select * From Cadastro_Clientes Where ((Cadastro_Clientes.FlagExclusao)=False)", CnnConexao, adOpenKeyset, adCmdTable
               With rstCadastro
                      .AddNew
                      !ID_Empresa = EmpresaID
                      !Codigo = ProximoCodigo
                      !Nome = UCase(CadastrarEstabelecimento)
                      !Fantasia = UCase(CadastrarEstabelecimento)
                      .Update
                      Let IDAdicao = !ID_Cliente
               End With
            Else
               rstCadastro.Open "Select * From Cadastro_fornecedor Where ((Cadastro_fornecedor.FlagExclusao)=False)", CnnConexao, adOpenKeyset, adCmdTable
               With rstCadastro
                      .AddNew
                      !ID_Empresa = EmpresaID
                      !Codigo = ProximoCodigo
                      !Nome = UCase(CadastrarEstabelecimento)
                      !Fantasia = UCase(CadastrarEstabelecimento)
                      .Update
                      Let IDAdicao = !ID_Fornecedor
               End With
            End If
            
            rstCadastro.Close
            Set rstCadastro = Nothing
            
            SCombos
            comEstabelecimento.id = IDAdicao
        End If
        
        comEstabelecimento.SetFocus
End Sub

Private Sub SOpenTable(argForm As String, argView As String, argFlag As Boolean)
          If argFlag Then rstContas.Close
          Let SqlViewContas = "Select * From Financeiro_Financas " & _
                              "Where (((Financeiro_Financas.FlagOperacao)=" & IIf(pFinanceiroOperation, "True", "False") & ") and ((Financeiro_Financas.FlagExclusao)=False) and ((Financeiro_Financas.FlagChequeCancelado)=False)) "
          S_Message "Estabelecendo comunicação com o servidor.."
          Set rstContas = CreateObject("ADODB.RecordSet")
          Set rstContas.ActiveConnection = CnnConexao
              rstContas.Open SqlViewContas, CnnConexao, adOpenKeyset, adCmdTable
          
End Sub

Private Sub SToExclude()
        
        On Error GoTo errGoSToExclude
        Dim Flag As Boolean
        
        If Trim(txtIDFinancas.Text) = vbNullString Then
           S_ErroBox "Sem Lançamento ativo...", _
                     "Para poder Cancelar é necessário que o Lançamento esteja ativo em tela.", _
                     "Cancelamento abortado..."
           GoTo GoSTExclude
        End If
                    
        If MsgBox("Deseja realmente Cancelar este Lançamento ?", _
                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                      "Pedido de Cancelamento...") = vbNo Then GoTo GoSTExclude
                    
        S_Message "Excluindo registro..."
                        If F_CancelRegister("Financeiro_Financas", txtIDFinancas.Text, "Financas") Then
                           MsgBox "Cancelamento concluido com sucesso...", vbExclamation, "Cancelamento de Registro"
                           txtStatus.Caption = "CANCELADO"
                           'If Left(EmpresaNome, 6) <> "HOTPAR" Then
                           '   CnnConexao.Execute "Delete * from Financeiro_Financas where ID_Financas = " & txtIDFinancas.Text
                           'End If
                           
                           SOpenTable "Financeiro_Financas", SqlViewContas, True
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
Private Sub SToExcludeLancamentoParcial()
          With MSHFlexGridParcelamento
                 If .TextMatrix(.Row, 4) = vbNullString Then
                    S_ErroBox "A linha que deseja excluir esta vazia.", _
                                  "Escolha uma linha que contenha valor.  Selecione esta linha e pressione Excluir.", _
                                  "Validação de Operação."
                 Else
                     .RemoveItem .Row
                     .AddItem vbNullString
                     .Row = .Rows - 1: .Col = 2
                 End If
          End With
          
          ActiveDateParcelamento.Visible = False
          ComboFormaDePagamento.Visible = False
          
          SCalculoTotalNaGrade
          SLastLine MSHFlexGridParcelamento
          S_FlexColor RGB(223, 220, 220), RGB(255, 255, 255), MSHFlexGridParcelamento
End Sub
Private Sub SCalculoTotalNaGrade()
          Dim pContadorLoop As Currency
          Dim xQuantidade As Integer
          Dim xValor As Currency

          txtTotalPago.Text = "0,00"
          With MSHFlexGridParcelamento
                 For pContadorLoop = 1 To .Rows - 1
                      If .TextMatrix(pContadorLoop, 4) = vbNullString Then Exit For
                      txtTotalPago.Text = Format(CDbl(txtTotalPago.Text) + CDbl(.TextMatrix(pContadorLoop, 4)), cMaskCurrency)
                 Next
           End With
           
           If CDbl(txtTotalPago.Text) = CDbl(txtValorTotal.Text) Then
              S_ErroBox "O Total Pago é igual ao Valor total", _
                        "Este documento esta quitado", _
                        "Validação de Valores"
              'TimerParcelamento.Interval = IIf(IniToShowItBlinks, 500, 0)
              actPagamento.Text = Date
              txtValorPago.Text = Format(txtTotalPago.Text, cMaskCurrency)
              CommandParcelamento(0).Enabled = True
              CommandParcelamento(0).SetFocus
           ElseIf CDbl(txtTotalPago.Text) > CDbl(txtValorTotal.Text) Then
                   S_ErroBox "O Valor informado é superior ao Valor Total do documento.", _
                                 "Informe um valor menor.", _
                                 "Validação de Valores"
                   CommandParcelamento(0).Enabled = False
           Else
              CommandParcelamento(0).Enabled = True
           End If
           
           S_EndOFMessage
End Sub
Private Sub SLastLine(aGrade As MSHFlexGrid)
        On Error GoTo errSLastLine
        Dim CountLine As Integer
        
        Let CountLine = 0
        aGrade.SetFocus
        For CountLine = 1 To aGrade.Rows - 1
          '  SendKeys "{DOWN}", True
        Next
        
errSLastLine:
           S_EndOFMessage
End Sub

Private Sub SToReport()
          ReDim pToReportOption(0 To 2, 0 To 2)
          If pFinanceiroOperation Then
             pToReportOption(0, 0) = "ContasAReceber": pToReportOption(0, 1) = 1
             pToReportOption(1, 0) = "Bancos": pToReportOption(1, 1) = 1
             S_ReportsFinanceiros "Rel_FinanceiroContasAReceber.rpt", "Financeiro_Financas", cOpcaoInDireta, IIf(Trim(txtIDFinancas.Text) = vbNullString, 0, txtIDFinancas.Text)
          Else
             pToReportOption(0, 0) = "ContasAPagar": pToReportOption(0, 1) = 1
             pToReportOption(1, 0) = "Bancos": pToReportOption(1, 1) = 1
             S_ReportsFinanceiros "Rel_FinanceiroContasAPagar.rpt", "Financeiro_Financas", cOpcaoInDireta, IIf(Trim(txtIDFinancas.Text) = vbNullString, 0, txtIDFinancas.Text)
          End If
End Sub

Private Sub SMSHFlexGridFinancas(argID As Integer)
        
        On Error Resume Next
        Let SqlView = "ID_Financas=" & argID
        
        SToNew
        With rstContas
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                .Find SqlView
                If Not .EOF Then SToLoad
             End If
        End With
        
        'mcroundbuttonMenu(1).Enabled = False
        If FrameFinancas(1).Enabled Then comEstabelecimento.SetFocus
End Sub

Private Sub STituloGradeReplicar()
          With MSHFlexGridReplicar
                  .Clear: .Rows = 2: .Cols = 4: .Row = 0:
                  .Col = 0: .Text = "Seqüência": .ColWidth(0) = 1200: .CellFontBold = True: .ColAlignment(0) = flexAlignCenterCenter
                  .Col = 1: .Text = "Data": .ColWidth(1) = 1400: .CellFontBold = True: .ColAlignment(1) = flexAlignCenterCenter
                  .Col = 2: .Text = "Sem": .ColWidth(2) = 1400: .CellFontBold = True: .ColAlignment(2) = flexAlignCenterCenter
                  .Col = 3: .Text = "Valor": .ColWidth(3) = 2100: .CellFontBold = True: .ColAlignment(3) = flexAlignRightCenter
                  .Row = 1
        End With
        
        FrameFinancas(2).Visible = False
        FrameFinancas(7).Visible = False
        FrameFinancas(5).Visible = True
End Sub

Private Sub SListViewHojeEAmanha(argLiveTomorrow As String)
        
        On Error Resume Next
        Select Case argLiveTomorrow
                 Case "Hoje": Let SqlView = "ID_Financas=" & Trim(Mid((ListViewHoje.SelectedItem.Key), 4, Len(ListViewHoje.SelectedItem.Key) - 3))
                 Case "Amanha": Let SqlView = "ID_Financas=" & Trim(Mid((ListViewAmanha.SelectedItem.Key), 4, Len(ListViewAmanha.SelectedItem.Key) - 3))
        End Select
        
        SToNew
        With rstContas
               If .RecordCount > 0 Then .MoveFirst
               .Find SqlView
               If Not .EOF Then SToLoad
        End With
        
        With FrameFinancas(0)
               .Left = 0
               .Visible = True
        End With
        'comEstabelecimento.SetFocus
End Sub

Private Sub SToSearch(argCalendario As Boolean)
         With ToolsSensitiveSearchCadastros
              If Not argCalendario Then
                  .PassVarWhoSql = IIf(pFinanceiroOperation, "SP_Return_FinanceiroReceitas", "SP_Return_FinanceiroDespesas")
                  .PassVarWhoForm = Me.Name
                  .PassVarWhoField = "ID"
                  .Show
              End If
          End With
          S_EndOFMessage
End Sub

Private Sub SToSearchNumber(argCalendario As Boolean)
          If Not argCalendario Then
             Dim Busca As String
             Let Busca = InputBox("Informe o número do Lançamento que deseja localizar.", "Busca pelo Número do Lançamento.")
             If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
                 With rstContas
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_Financas=" & Busca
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
         End If
         
         S_EndOFMessage
End Sub

Private Sub SFirstRegister(argFlag As Boolean)
          If argFlag Then
             MonthViewContas.Day = 1
             Let DataAtual = CVDate("1/" & CStr(Month(DataAtual)) & "/" & CStr(Year(DataAtual)))
             SGrades DataAtual, 2, OptionButtonCalendario(0).Value
          Else
              If F_NavigateRegister(rstContas, MOVE_FIRST, Me) Then SToLoad
          End If
End Sub

Private Sub SNextRegister(argFlag As Boolean)
          If argFlag Then
          MonthViewContas.SetFocus
             
             MonthViewContas.Day = Day(DataAtual + 1)
             If Month(DataAtual + 1) <> Month(DataAtual) Then MonthViewContas.Month = Month(DataAtual + 1)
             Let DataAtual = (DataAtual + 1)
             SGrades DataAtual, 2, OptionButtonCalendario(0).Value
          Else
              If F_NavigateRegister(rstContas, MOVE_NEXT, Me) Then SToLoad
          End If
End Sub

Private Sub SPreviousRegister(argFlag As Boolean)
          If argFlag Then
             If Month(DataAtual - 1) <> Month(DataAtual) Then MonthViewContas.Month = Month(DataAtual - 1)
             MonthViewContas.Day = Day(DataAtual - 1)
             Let DataAtual = (DataAtual - 1)
             SGrades DataAtual, 2, OptionButtonCalendario(0).Value
          Else
              If F_NavigateRegister(rstContas, MOVE_PREVIOUS, Me) Then SToLoad
          End If
End Sub

Private Sub SLastRegister(argFlag As Boolean)
          If argFlag Then
             MonthViewContas.Day = Day(F_LastDateOfMonth(DataAtual))
             Let DataAtual = F_LastDateOfMonth(DataAtual)
             SGrades DataAtual, 2, OptionButtonCalendario(0).Value
          Else
              If F_NavigateRegister(rstContas, MOVE_LAST, Me) Then SToLoad
          End If
End Sub

Private Sub SLancamentosDoDia(argDate As Date, argEscolha As Integer)
        
        On Error GoTo GoSListViewGrades
        
        Dim SqlViewPeloVencimento As String
        Dim SqlViewPelaPrevisao As String
        
        '0 - Todas
        '1 - Vencidas
        '2 - a Vencer
        '3 - Em aberto
        '4 -
        S_Message "Estabelecendo conexão com a Base..."
                      Select Case argEscolha
                               Case 0 'Todas
                                      If pFinanceiroOperation Then
                                         Let SqlViewPeloVencimento = "SELECT Financeiro_Financas.ID_Financas, Cadastro_Clientes." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao " & _
                                                                                 "FROM (Financeiro_Financas " & _
                                                                                 "LEFT JOIN Cadastro_Clientes ON Financeiro_Financas.ID_Estabelecimento = Cadastro_Clientes.ID_Cliente " & ")" & _
                                                                                 "LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                 "WHERE Financeiro_Financas.FlagOperacao=True AND " & _
                                                                                            " Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                            " Financeiro_Financas.FlagChequeCancelado=False AND " & _
                                                                                            " Financeiro_Financas.FlagCancelado = False"
                                                                                            
                                         Let SqlViewPelaPrevisao = "SELECT Financeiro_Financas.ID_Financas, Cadastro_Clientes." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento,Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao " & _
                                                                             "FROM (Financeiro_Financas " & _
                                                                             "LEFT JOIN Cadastro_Clientes ON Financeiro_Financas.ID_Estabelecimento = Cadastro_Clientes.ID_Cliente " & ")" & _
                                                                             "LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                             "WHERE Financeiro_Financas.FlagOperacao=True AND " & _
                                                                                        " Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                        " Financeiro_Financas.FlagChequeCancelado=False AND " & _
                                                                                        " Financeiro_Financas.FlagCancelado = False"

                                      Else
                                          Let SqlViewPeloVencimento = "SELECT Financeiro_Financas.ID_Financas, Cadastro_fornecedor." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor " & _
                                                                                  "FROM (Financeiro_Financas " & _
                                                                                  "LEFT JOIN Cadastro_fornecedor ON Financeiro_Financas.ID_Estabelecimento = Cadastro_fornecedor.ID_Fornecedor " & ")" & _
                                                                                  "WHERE Financeiro_Financas.FlagOperacao=False AND " & _
                                                                                              " Financeiro_Financas.FlagExclusao =False AND " & _
                                                                                              " Financeiro_Financas.FlagChequeCancelado=False AND " & _
                                                                                              " Financeiro_Financas.FlagCancelado = False"
                                          Let SqlViewPelaPrevisao = "SELECT Financeiro_Financas.ID_Financas, Cadastro_fornecedor." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor " & _
                                                                             "FROM Financeiro_Financas " & _
                                                                             "LEFT JOIN Cadastro_fornecedor ON Financeiro_Financas.ID_Estabelecimento = Cadastro_fornecedor.ID_Fornecedor " & _
                                                                             "WHERE Financeiro_Financas.FlagOperacao=False AND " & _
                                                                                         " Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                         " Financeiro_Financas.FlagChequeCancelado=False AND " & _
                                                                                         " Financeiro_Financas.FlagCancelado = False"
                                      End If
                               Case 1 'Recebidas/Pagas
                                      If pFinanceiroOperation Then
                                         Let SqlViewPeloVencimento = "SELECT Financeiro_Financas.ID_Financas, Cadastro_Clientes." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao " & _
                                                                                 "FROM (Financeiro_Financas " & _
                                                                                 "LEFT JOIN Cadastro_Clientes ON Financeiro_Financas.ID_Estabelecimento = Cadastro_Clientes.ID_Cliente " & ") " & _
                                                                                 "LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                 "WHERE Financeiro_Financas.ValorPago > 0  AND " & _
                                                                                            " Financeiro_Financas.FlagOperacao=True AND " & _
                                                                                            " Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                            " Financeiro_Financas.FlagCancelado = False"
                                         Let SqlViewPelaPrevisao = "SELECT Financeiro_Financas.ID_Financas, Cadastro_Clientes." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor,  Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao " & _
                                                                             "FROM (Financeiro_Financas " & _
                                                                             "LEFT JOIN Cadastro_Clientes ON Financeiro_Financas.ID_Estabelecimento = Cadastro_Clientes.ID_Cliente " & ") " & _
                                                                             "LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                             "WHERE Financeiro_Financas.ValorPago > 0 AND " & _
                                                                                        " Financeiro_Financas.FlagOperacao=True AND " & _
                                                                                        " Financeiro_Financas.FlagExclusao =False AND " & _
                                                                                        " Financeiro_Financas.FlagCancelado = False"
                                      Else
                                          Let SqlViewPeloVencimento = "SELECT Financeiro_Financas.ID_Financas, Cadastro_fornecedor." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor " & _
                                                                                  "FROM Financeiro_Financas " & _
                                                                                  "LEFT JOIN Cadastro_fornecedor ON Financeiro_Financas.ID_Estabelecimento = Cadastro_fornecedor.ID_Fornecedor " & _
                                                                                  "WHERE Financeiro_Financas.ValorPago > 0 AND " & _
                                                                                              " Financeiro_Financas.FlagOperacao=False AND " & _
                                                                                              " Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                              " Financeiro_Financas.FlagCancelado = False"
                                          Let SqlViewPelaPrevisao = "SELECT Financeiro_Financas.ID_Financas, Cadastro_fornecedor." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor " & _
                                                                             "FROM Financeiro_Financas " & _
                                                                             "LEFT JOIN Cadastro_fornecedor ON Financeiro_Financas.ID_Estabelecimento = Cadastro_fornecedor.ID_Fornecedor " & _
                                                                             "WHERE Financeiro_Financas.ValorPago > 0 AND " & _
                                                                                         " Financeiro_Financas.FlagOperacao=False AND " & _
                                                                                         " Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                         " Financeiro_Financas.FlagCancelado = False"
                                      End If
                               Case 2 'a receber/a pagar
                                      If pFinanceiroOperation Then
                                         Let SqlViewPeloVencimento = "SELECT Financeiro_Financas.ID_Financas, Cadastro_Clientes." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor " & _
                                                                                 "FROM (Financeiro_Financas " & _
                                                                                 "LEFT JOIN Cadastro_Clientes ON Financeiro_Financas.ID_Estabelecimento = Cadastro_Clientes.ID_Cliente " & ") " & _
                                                                                 "LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                 "WHERE Financeiro_Financas.DataVencimento>=#" & Format(argDate, cMaskDateSql) & "# AND " & _
                                                                                            " Financeiro_Financas.ValorPago=0 AND " & _
                                                                                            " Financeiro_Financas.FlagOperacao=True AND " & _
                                                                                            " Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                            " Financeiro_Financas.FlagCancelado = False"
                                         Let SqlViewPelaPrevisao = "SELECT Financeiro_Financas.ID_Financas, Cadastro_Clientes." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor " & _
                                                                             "FROM (Financeiro_Financas " & _
                                                                             "LEFT JOIN Cadastro_Clientes ON Financeiro_Financas.ID_Estabelecimento = Cadastro_Clientes.ID_Cliente " & ") " & _
                                                                             "LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                             "WHERE Financeiro_Financas.DataPrevisao>=#" & Format(argDate, cMaskDateSql) & "# AND " & _
                                                                                        "Financeiro_Financas.ValorPago=0 AND " & _
                                                                                        "Financeiro_Financas.FlagOperacao=True AND " & _
                                                                                        "Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                        "Financeiro_Financas.FlagCancelado = False"
                                      Else
                                          Let SqlViewPeloVencimento = "SELECT Financeiro_Financas.ID_Financas, Cadastro_fornecedor." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor " & _
                                                                                  "FROM Financeiro_Financas " & _
                                                                                  "LEFT JOIN Cadastro_fornecedor ON Financeiro_Financas.ID_Estabelecimento = Cadastro_fornecedor.ID_Fornecedor " & _
                                                                                  "WHERE Financeiro_Financas.DataVencimento>=#" & Format(argDate, cMaskDateSql) & "# AND " & _
                                                                                              " Financeiro_Financas.ValorPago=0 AND " & _
                                                                                              " Financeiro_Financas.FlagOperacao=False AND " & _
                                                                                              " Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                              " Financeiro_Financas.FlagCancelado = False"
                                          Let SqlViewPelaPrevisao = "SELECT Financeiro_Financas.ID_Financas, Cadastro_fornecedor." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor " & _
                                                                             "FROM Financeiro_Financas " & _
                                                                             "LEFT JOIN Cadastro_fornecedor ON Financeiro_Financas.ID_Estabelecimento = Cadastro_fornecedor.ID_Fornecedor " & _
                                                                             "WHERE Financeiro_Financas.DataPrevisao>=#" & Format(argDate, cMaskDateSql) & "# AND " & _
                                                                                        "Financeiro_Financas.ValorPago=0 AND " & _
                                                                                        "Financeiro_Financas.FlagOperacao=False AND " & _
                                                                                        "Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                        "Financeiro_Financas.FlagCancelado = False"
                                      End If
                               Case 3 'em aberto
                                      If pFinanceiroOperation Then
                                         Let SqlViewPeloVencimento = "SELECT Financeiro_Financas.ID_Financas, Financeiro_Financas.FlagStatus, Cadastro_Clientes." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor, Vendas_Orcamentos.Situacao  " & _
                                                                                 "FROM (Financeiro_Financas " & _
                                                                                 "LEFT JOIN Cadastro_Clientes ON Financeiro_Financas.ID_Estabelecimento = Cadastro_Clientes.ID_Cliente " & ") " & _
                                                                                 "LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                 "WHERE Financeiro_Financas.DataVencimento<#" & Format(argDate, cMaskDateSql) & "# AND " & _
                                                                                             " Financeiro_Financas.ValorPago=0 AND " & _
                                                                                             " Financeiro_Financas.FlagOperacao=True AND " & _
                                                                                             " Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                             " Financeiro_Financas.FlagCancelado = False"
                                         Let SqlViewPelaPrevisao = "SELECT Financeiro_Financas.ID_Financas, Financeiro_Financas.FlagStatus, Cadastro_Clientes." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor, Vendas_Orcamentos.Situacao " & _
                                                                             "FROM (Financeiro_Financas " & _
                                                                             "LEFT JOIN Cadastro_Clientes ON Financeiro_Financas.ID_Estabelecimento = Cadastro_Clientes.ID_Cliente " & ") " & _
                                                                             "WHERE Financeiro_Financas.DataPrevisao<#" & Format(argDate, cMaskDateSql) & "# AND " & _
                                                                                        "Financeiro_Financas.ValorPago=0 AND " & _
                                                                                        "Financeiro_Financas.FlagOperacao=True AND " & _
                                                                                        "Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                        "Financeiro_Financas.FlagCancelado = False"
                                      Else
                                          Let SqlViewPeloVencimento = "SELECT Financeiro_Financas.ID_Financas, Cadastro_fornecedor." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor " & _
                                                                                  "FROM Financeiro_Financas " & _
                                                                                  "LEFT JOIN Cadastro_fornecedor ON Financeiro_Financas.ID_Estabelecimento = Cadastro_fornecedor.ID_Fornecedor " & _
                                                                                  "WHERE Financeiro_Financas.DataVencimento <#" & Format(argDate, cMaskDateSql) & "# AND " & _
                                                                                              " Financeiro_Financas.ValorPago=0 AND " & _
                                                                                              " Financeiro_Financas.FlagOperacao=False AND " & _
                                                                                              " Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                              " Financeiro_Financas.FlagCancelado = False"
                                          Let SqlViewPelaPrevisao = "SELECT Financeiro_Financas.ID_Financas, Cadastro_fornecedor." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor " & _
                                                                             "FROM Financeiro_Financas " & _
                                                                             "LEFT JOIN Cadastro_fornecedor ON Financeiro_Financas.ID_Estabelecimento = Cadastro_fornecedor.ID_Fornecedor " & _
                                                                             "WHERE Financeiro_Financas.DataPrevisao<#" & Format(argDate, cMaskDateSql) & "# AND " & _
                                                                                        "Financeiro_Financas.ValorPago=0 AND " & _
                                                                                        "Financeiro_Financas.FlagOperacao=False AND " & _
                                                                                        "Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                        "Financeiro_Financas.FlagCancelado = False"
                                      End If
                               Case 4
                                      If Trim(argDate) <> vbNullString Then
                                        If pFinanceiroOperation Then
                                           Let SqlViewPeloVencimento = "SELECT Financeiro_Financas.ID_Financas, Cadastro_Clientes." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor " & _
                                                                                   " FROM (Financeiro_Financas " & _
                                                                                   "  LEFT JOIN Cadastro_Clientes ON Financeiro_Financas.ID_Estabelecimento = Cadastro_Clientes.ID_Cliente " & ") " & _
                                                                                   "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                   "  WHERE Financeiro_Financas.DataVencimento=#" & Format(argDate, cMaskDateSql) & "# AND " & _
                                                                                               " Financeiro_Financas.ValorPago=0 AND " & _
                                                                                               " Financeiro_Financas.FlagOperacao=True AND " & _
                                                                                               " Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                               " Financeiro_Financas.FlagCancelado = False"
                                                                                               
                                           Let SqlViewPelaPrevisao = "SELECT Financeiro_Financas.ID_Financas, Cadastro_Clientes." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor  " & _
                                                                               "FROM (Financeiro_Financas " & _
                                                                               "LEFT JOIN Cadastro_Clientes ON Financeiro_Financas.ID_Estabelecimento = Cadastro_Clientes.ID_Cliente " & ") " & _
                                                                               "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                               "WHERE Financeiro_Financas.DataPrevisao=#" & Format(argDate, cMaskDateSql) & "# AND " & _
                                                                                      " Financeiro_Financas.ValorPago=0 AND " & _
                                                                                      " Financeiro_Financas.FlagOperacao=True AND " & _
                                                                                      " Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                      " Financeiro_Financas.FlagCancelado = False"
                                        Else
                                            Let SqlViewPeloVencimento = "SELECT Financeiro_Financas.ID_Financas, Cadastro_fornecedor." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor " & _
                                                                                    "FROM Financeiro_Financas " & _
                                                                                    "LEFT JOIN Cadastro_fornecedor ON Financeiro_Financas.ID_Estabelecimento = Cadastro_fornecedor.ID_Fornecedor " & _
                                                                                    "WHERE Financeiro_Financas.DataVencimento=#" & Format(argDate, cMaskDateSql) & "# AND " & _
                                                                                                " Financeiro_Financas.ValorPago=0 AND " & _
                                                                                                " Financeiro_Financas.FlagOperacao=False AND " & _
                                                                                                " Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                                " Financeiro_Financas.FlagCancelado = False"
                                            Let SqlViewPelaPrevisao = "SELECT Financeiro_Financas.ID_Financas, Cadastro_fornecedor." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor " & _
                                                                               "FROM Financeiro_Financas " & _
                                                                               "LEFT JOIN Cadastro_fornecedor ON Financeiro_Financas.ID_Estabelecimento = Cadastro_fornecedor.ID_Fornecedor " & _
                                                                               "WHERE Financeiro_Financas.DataPrevisao=#" & Format(argDate, cMaskDateSql) & "# AND " & _
                                                                                     "Financeiro_Financas.ValorPago=0 AND " & _
                                                                                     "Financeiro_Financas.FlagOperacao=False AND " & _
                                                                                     "Financeiro_Financas.FlagExclusao=False AND " & _
                                                                                     "Financeiro_Financas.FlagCancelado = False"
                                        End If
                                      End If
                      End Select
                      Dim rstLancamentoPeloVencimento As New ADODB.Recordset
                      Set rstLancamentoPeloVencimento = CreateObject("ADODB.Recordset")
                      Set rstLancamentoPeloVencimento.ActiveConnection = CnnConexao
                          rstLancamentoPeloVencimento.Open SqlViewPeloVencimento, , adOpenStatic, adLockReadOnly
                      
                      Dim rstLancamentoPelaPrevisao As New ADODB.Recordset
                      Set rstLancamentoPelaPrevisao = CreateObject("ADODB.Recordset")
                      Set rstLancamentoPelaPrevisao.ActiveConnection = CnnConexao
                          rstLancamentoPelaPrevisao.Open SqlViewPelaPrevisao, , adOpenStatic, adLockReadOnly
 
        S_Message "Carrega grade pelo vencimento..."
                        With MSHFlexGridPeloVencimento
                               .Rows = 2: .Cols = 2
                               .Row = 0: .Col = 0: .Text = "No": .ColWidth(0) = 500: .ColAlignment(0) = flexAlignRightCenter
                                         .Col = 1: .Text = IIf(pFinanceiroOperation, "Cliente", "Fornecedor"): .ColWidth(1) = 3300: .ColAlignment(1) = flexAlignLeftCenter
                        End With
                        
                        With rstLancamentoPeloVencimento
                               If .RecordCount > 0 Then
                                    .MoveLast: .MoveFirst
                                    Do While Not .EOF
                                                MSHFlexGridPeloVencimento.TextMatrix(MSHFlexGridPeloVencimento.Rows - 1, 0) = !ID_Financas
                                                MSHFlexGridPeloVencimento.TextMatrix(MSHFlexGridPeloVencimento.Rows - 1, 1) = IIf(IsNull(!Estabelecimento), vbNullString, !Estabelecimento)
                                                MSHFlexGridPeloVencimento.AddItem vbNullString
                                                .MoveNext
                                     Loop
                                End If
                                .Close
                        End With
                        Set rstLancamentoPeloVencimento = Nothing
                        S_FlexColor RGB(223, 220, 220), RGB(255, 255, 255), MSHFlexGridPeloVencimento
                        
        S_Message "Carrega grade pela previsão..."
                        With MSHFlexGridPelaPrevisao
                               .Clear
                               .Rows = 2: .Cols = 2
                               
                               .Row = 0: .Col = 0: .Text = "No": .ColWidth(0) = 500: .ColAlignment(0) = flexAlignRightCenter
                                             .Col = 1: .Text = IIf(pFinanceiroOperation, "Cliente", "Fornecedor"): .ColWidth(1) = 2500: .ColAlignment(1) = flexAlignLeftCenter
                        End With
                        
                        With rstLancamentoPelaPrevisao
                               If .RecordCount > 0 Then
                                    .MoveLast: .MoveFirst
                                    Do While Not .EOF
                                                MSHFlexGridPelaPrevisao.TextMatrix(MSHFlexGridPelaPrevisao.Rows - 1, 0) = !ID_Financas
                                                MSHFlexGridPelaPrevisao.TextMatrix(MSHFlexGridPelaPrevisao.Rows - 1, 1) = IIf(IsNull(!Estabelecimento), vbNullString, !Estabelecimento)
                                                MSHFlexGridPelaPrevisao.AddItem vbNullString
                                                .MoveNext
                                     Loop
                                End If
                                .Close
                        End With
                        Set rstLancamentoPelaPrevisao = Nothing
                        S_FlexColor RGB(223, 220, 220), RGB(255, 255, 255), MSHFlexGridPelaPrevisao
                        
GoSListViewGrades:
              S_EndOFMessage
End Sub

Private Sub STotalLancamento()
      txtTotal.Text = Format(IIf(txtValor.Text = vbNullString, 0, CDbl(txtValor.Text)) - IIf(txtParcial.Text = vbNullString, 0, CDbl(txtParcial.Text)), cMaskCurrency)
End Sub
Private Sub SToLoad()
        On Error GoTo errGoSToLoad
        
        SToNew
        With rstContas
             If .BOF Then GoTo GoSToLoad
             If .EOF Then GoTo GoSToLoad
                 
             txtIDFinancas.Text = !ID_Financas
             If Not IsNull(!ID_Estabelecimento) Then IDEstabelecimento = !ID_Estabelecimento
             If Not IsNull(!ID_Estabelecimento) Then comEstabelecimento.id = !ID_Estabelecimento
             If Not IsNull(!ID_TipoDocumento) Then ComTipoDocumento.id = !ID_TipoDocumento
             If Not IsNull(!Documento) Then txtDocumento.Text = !Documento
             If Not IsNull(!NotaFiscal) Then TxtNotaFiscal.Text = !NotaFiscal
             If Not IsNull(!ID_SubGrupo) Then comSubGrupo.id = !ID_SubGrupo
             If Not IsNull(!DataCadastro) Then actRegistro.Text = !DataCadastro
             If Not IsNull(!Valor) Then txtValor.Text = Format(!Valor, cMaskCurrency)
             If Not IsNull(!Valor) Then ValorLancto = Format(!Valor, cMaskCurrency)
             'If Not IsNull(!ValorJuros) Then TxtJuros.Text = Format(!ValorJuros, cMaskCurrency)
             'If Not IsNull(!ValorDesconto) Then txtDesconto.Text = Format(!ValorDesconto, cMaskCurrency)
             If Not IsNull(!ValorParcial) Then txtParcial.Text = Format(!ValorParcial, cMaskCurrency)
             If Not IsNull(!DataPrevisao) Then actPrevisao.Text = !DataPrevisao
             If Not IsNull(!DataVencimento) Then actVencimento.Text = !DataVencimento
             If Not IsNull(!DataPagamento) Then actPagamento.Text = !DataPagamento
             If Not IsNull(!DataProtesto) Then ActDataProtesto.Text = !DataProtesto
             If Not IsNull(!ValorPago) Then txtValorPago.Text = Format(!ValorPago, cMaskCurrency)
             If Not IsNull(!ID_Banco) Then comBancos.id = !ID_Banco
             If Not IsNull(!ID_FormaPagamento) Then ComFormaPagamento.id = !ID_FormaPagamento
             If Not IsNull(!Objeto) Then txtObjeto.Text = !Objeto
             If Not IsNull(!ID_Pedido) Then txtPedido.Text = !ID_Pedido
             STotalLancamento
             FrameFinancas(2).Visible = True
             FrameFinancas(5).Visible = False
             FrameFinancas(7).Visible = False
             If !FlagCancelado Then
                     txtStatus.Caption = "CANCELADO"
                     txtStatus.BackColor = vbCyan
                     mcroundbuttonMenu(7).Enabled = False
                     mcroundbuttonMenu(6).Enabled = False
             Else
                    mcroundbuttonMenu(7).Enabled = True
                    mcroundbuttonMenu(6).Enabled = True
                    If !FlagStatus And pFinanceiroOperation Then
                       LabelStatus(0).Caption = "Recebido"
                       'If actVencimento.Text = actPagamento.Text Then
                       '      txtStatus.Caption = "A VISTA"
                       'Else
                             txtStatus.Caption = "RECEBIDO"
                       'End If
                       txtStatus.BackColor = vbGreen
                       FrameFinancas(1).Enabled = False
                       FrameFinancas(2).Enabled = False
                    ElseIf Not !FlagStatus And pFinanceiroOperation Then
                           LabelStatus(0).Caption = "a Receber"
                           txtStatus.Caption = "A RECEBER"
                           'mcroundbuttonMenu(2).Enabled = False
                            txtStatus.BackColor = vbRed
                    ElseIf !FlagStatus And Not pFinanceiroOperation Then
                           LabelStatus(0).Caption = "Pago"
                           txtStatus.Caption = "PAGO"
                           txtStatus.BackColor = vbGreen
                           FrameFinancas(1).Enabled = False
                           FrameFinancas(2).Enabled = False
                    ElseIf Not !FlagStatus And Not pFinanceiroOperation Then
                           LabelStatus(0).Caption = "A Pagar"
                           txtStatus.Caption = "A PAGAR"
                           txtStatus.BackColor = vbRed
                           mcroundbuttonMenu(2).Enabled = True
                    Else
                        LabelStatus(0).Caption = IIf(pFinanceiroOperation, "Nova Receita", "Nova Despesa")
                        txtStatus.Caption = IIf(pFinanceiroOperation, "Nova Receita", "Nova Despesa")
                    End If
             End If
             
             If !DataVencimento <> actDataAtual.Text Then
                'actDataAtual.Text = !DataCadastro
                 actDataAtual.Text = !DataVencimento
                'SLancamentosDoDia !DataCadastro, 4
                 SLancamentosDoDia !DataVencimento, 4
             End If
          End With
          txtTotal.Text = Format(CDbl(txtValor.Text) - CDbl(txtParcial.Text), cMaskCurrency)
GoSToLoad:
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
   
    S_EndOFMessage
End Sub
Private Sub SLoadForGrade()
On Error GoTo ErroLoadForGrade
          Dim rstConsultaParcelamento As New ADODB.Recordset
          Dim cmdConsultaParcelamento As New ADODB.Command
          
          Set cmdConsultaParcelamento.ActiveConnection = CnnConexao
              cmdConsultaParcelamento.CommandText = "[SP_ListarOsLancamentosParciais]"
          Set rstConsultaParcelamento = cmdConsultaParcelamento.Execute(, txtIDFinancas.Text, adCmdStoredProc)
          With rstConsultaParcelamento
                 If .RecordCount > 0 Then .MoveLast: .MoveFirst
                 While Not .EOF
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 0) = !ID_Parcelamento
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 1) = !ID_FormaDePagamento
                         ComboFormaDePagamento.id = !ID_FormaDePagamento
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 2) = ComboFormaDePagamento.Text
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 3) = IIf(IsNull(!NroCheque), vbNullString, !NroCheque)
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 4) = IIf(IsNull(!ValorPago), vbNullString, Format(!ValorPago, cMaskCurrency))
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 5) = IIf(IsNull(!data), vbNullString, !data)
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 6) = IIf(IsNull(!Observacao), vbNullString, !Observacao)
                         txtTotalPago.Text = Format(!ValorPago, cMaskCurrency)
                         MSHFlexGridParcelamento.AddItem vbNullString
                         
                         .MoveNext
                 Wend
                 .Close
                 Set rstConsultaParcelamento = Nothing
          End With
          
          SCalculoTotalNaGrade
          SLastLine MSHFlexGridParcelamento
          S_FlexColor RGB(223, 220, 220), RGB(255, 255, 255), MSHFlexGridParcelamento
ErroLoadForGrade:
End Sub

Private Sub SPosicionamento()
         On Error Resume Next
        
          With rstContas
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

        Dim IDFinancas As Integer
        Dim resposta As Boolean
        Dim CountForSave As Integer
        Dim CountWhenSave As Integer
        Dim Alterou As Boolean
        Dim axDocumento As String
        Dim axNotaFiscal As String
        
        S_Message "Consistindo dados para gravação..."
                    If Not FFinancas("Estabelecimento") Then GoTo GoSToSave
                    If Not FFinancas("TipoDocumento") Then GoTo GoSToSave
                    If Not FFinancas("Documento") Then GoTo GoSToSave
                    If Not FFinancas("NotaFiscal") Then GoTo GoSToSave
                    If Not FFinancas("Grupos") Then GoTo GoSToSave
                    If Not FFinancas("Vencimento") Then GoTo GoSToSave
                    If Not FFinancas("Valor") Then GoTo GoSToSave
                    If Not FFinancas("ValorPago") Then GoTo GoSToSave
                    If Not FFinancas("Pagamento") Then GoTo GoSToSave
                    If Not FFinancas("Banco") Then GoTo GoSToSave
                    
         'Salvar quantas vezes
         If FlagReplicarON Then
            Let CountWhenSave = ComboReplicar.Text
         Else
            Let CountWhenSave = 1
         End If
         
         S_Message "Gravando..."
   
                         For CountForSave = 1 To CountWhenSave
                              With rstContas
                                     If Trim(txtIDFinancas.Text) = vbNullString Then
                                         .AddNew
                                     Else
                                         If .RecordCount > 0 Then .MoveFirst
                                         .Find "ID_Financas=" & txtIDFinancas.Text
                                         If Not .EOF Then
                                            If MsgBox("Lançamento já existe. Deseja altera-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                            Alterou = True
                                         Else
                                            .AddNew
                                         End If
                                      End If
                                      If FlagReplicarON Then
                                          axDocumento = txtDocumento.Text & "/" & CountForSave
                                          axNotaFiscal = TxtNotaFiscal.Text      '& "/" & CountForSave
                                      Else
                                          axDocumento = txtDocumento.Text
                                          axNotaFiscal = TxtNotaFiscal.Text
                                      End If
                                      
                                     !ID_Empresa = EmpresaID
                                     !ID_Estabelecimento = comEstabelecimento.id
                                     !ID_TipoDocumento = ComTipoDocumento.id
                                     !DataCadastro = IIf(Trim(actRegistro.Text) = vbNullString, Null, actRegistro.Text)
                                     !Documento = IIf(Trim(axDocumento) = vbNullString, Null, axDocumento)
                                     !NotaFiscal = IIf(Trim(axNotaFiscal) = vbNullString, Null, axNotaFiscal)
                                     !ID_SubGrupo = comSubGrupo.id
                                     If Not IsNull(!DataCadastro) Then !DataCadastro = IIf(Trim(actRegistro.Text) = vbNullString, Null, actRegistro.Text)
                                     !Valor = CDbl(IIf(Trim(txtValor.Text) = vbNullString, 0, txtValor.Text))
                                     !ValorParcial = CDbl(IIf(Trim(txtParcial.Text) = vbNullString, 0, txtParcial.Text))
                                     
                                     If FlagReplicarON Then
                                        !Valor = CDbl(IIf(Trim(MSHFlexGridReplicar.TextMatrix(CountForSave, 3)) = vbNullString, 0, MSHFlexGridReplicar.TextMatrix(CountForSave, 3)))
                                        !DataVencimento = MSHFlexGridReplicar.TextMatrix(CountForSave, 1)
                                        !DataPrevisao = MSHFlexGridReplicar.TextMatrix(CountForSave, 1)
                                     Else
                                         !DataVencimento = IIf(Trim(actVencimento.Text) = vbNullString, Null, actVencimento.Text)
                                         !DataPrevisao = IIf(Trim(actPrevisao.Text) = vbNullString, Null, actPrevisao.Text)
                                     End If
                                     !Objeto = IIf(Trim(txtObjeto.Text) = vbNullString, vbNullString, txtObjeto.Text)
                                     !ValorPago = CDbl(IIf(Trim(txtValorPago.Text) = vbNullString, "0", txtValorPago.Text))
                                     !DataPagamento = IIf(actPagamento.Text = vbNullString, Null, actPagamento.Text)
                                     !DataProtesto = IIf(ActDataProtesto.Text = vbNullString, Null, ActDataProtesto.Text)
                                     !ID_Banco = comBancos.id
                                     !ID_FormaPagamento = ComFormaPagamento.id
                                     !FlagStatus = actPagamento.Text <> vbNullString
                                     !FlagOperacao = pFinanceiroOperation
                                     If IsNull(!FlagCancelado) Then !FlagCancelado = False
                                     .Update
                                     txtIDFinancas.Tag = !ID_Financas
                                     
                                                                                      
                                     If !FlagStatus And pFinanceiroOperation Then
                                        LabelStatus(0).Caption = "Recebido"
                                        txtStatus.Caption = "RECEBIDO"
                                        
                                     ElseIf Not !FlagStatus And pFinanceiroOperation Then
                                             LabelStatus(0).Caption = "a Receber"
                                             txtStatus.Caption = "A RECEBER"
                                     ElseIf !FlagStatus And Not pFinanceiroOperation Then
                                             LabelStatus(0).Caption = "Pago"
                                             txtStatus.Caption = "PAGO"
                                     ElseIf Not !FlagStatus And Not pFinanceiroOperation Then
                                             LabelStatus(0).Caption = "A Pagar"
                                             txtStatus.Caption = "A PAGAR"
                                     Else
                                        LabelStatus(0).Caption = IIf(pFinanceiroOperation, "Nova Receita", "Nova Despesa")
                                        txtStatus.Caption = IIf(pFinanceiroOperation, "Nova Receita", "Nova Despesa")
                                     End If
                                     If !FlagCancelado <> vbNullString Then
                                         If !FlagCancelado Then txtStatus.Caption = "CANCELADO"
                                     End If
                              End With
                         Next
                         SLancamentosDoDia IIf(actDataAtual.Text = vbNullString, Date, actDataAtual.Text), 4
                         If Not Alterou Then
                                rstContas.MoveLast
                                SToLoad
                         End If
                         Alterou = False
                         
                         MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                         
                         'comEstabelecimento.SetFocus
        
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
    S_ErroBox "Não foi possivel gravar esse lançamento.", _
              "Verifiquei as informações em tela, há alguma informação fora do padrão.", _
              "Consistência de Dados"
    S_EndOFMessage
End Sub
Private Sub StosaveLancamentoParcial()
          On Error GoTo errGoSToSaveLancamentoParcial
        
          Dim CountDetalhes As Integer
          
          If MsgBox("Confirme o Lançamento da Parcela", _
                        vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                        "Gravação e/ou Alteração") = vbNo Then GoTo GoSToSave
          
       
          
          'Excluir os atuais na banco de dados
          S_Message "Marcando para exclusao todos os itens"
                        CnnConexao.Execute "Delete * from Financeiro_FinancasParcelamento " & _
                                           "Where ID_Financas=" & txtIDFinancas.Text
                                        
          S_Message "Gravando os detalhes do orçamento"
                            With rstParcelamento
                                   Dim SomaDoTotalDePagamento As Currency
                                   For CountDetalhes = 1 To MSHFlexGridParcelamento.Rows - 1
                                        If Trim(MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 4)) <> vbNullString Then
                                           .AddNew
                                           !ID_Financas = txtIDFinancas.Text
                                           !ID_FormaDePagamento = MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 1)
                                           !ValorPago = CDbl(MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 4))
                                           !ValorTotal = CDbl(txtValorTotal.Text)
                                           !NroCheque = IIf(MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 3) = vbNullString, Null, MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 3))
                                           !data = MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 5)
                                           !Observacao = IIf(UCase(MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 6)) = vbNullString, Null, UCase(MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 6)))
                                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                                           SomaDoTotalDePagamento = SomaDoTotalDePagamento + !ValorPago
                                           .Update
                                        End If
                                   Next
                                   'If pFlagParcelamento Then FinanceiroFinanceiro.txtRefazerParcelamento.Text = txtIDFinancas.Text
                             End With
                             
           S_Message "Verificar se os pagamentos/recebimentos parciais atingiram o total do título."
                           Dim ValorDoTitulo As Currency
                           Dim ValorParcial As Currency

                           'Documento no financeiro
                           Dim rstFinanceiro As New ADODB.Recordset
                           Dim rstLancamentosParciais As New ADODB.Recordset
                           Dim cmdLancamentosParciais As New ADODB.Command
                           
                           'Abrindo o financeiro para procurar o valor total do titulo
                           rstFinanceiro.Open "Select * From Financeiro_Financas Where (((Financeiro_Financas.FlagExclusao)=False) and ((Financeiro_Financas.ID_Financas)=" & txtIDFinancas.Text & "))", _
                                                     CnnConexao, adOpenKeyset, adCmdTable
                           With rstFinanceiro
                                  If .RecordCount > 0 Then Let ValorDoTitulo = IIf(IsNull(!Valor), 0, !Valor)
                           End With

                           'Abrindo os parciais e somando para comparar
                           Set cmdLancamentosParciais.ActiveConnection = CnnConexao
                               cmdLancamentosParciais.CommandText = "SP_SomaDosLancamentosParciais"
                           Set rstLancamentosParciais = cmdLancamentosParciais.Execute(, Array(txtIDFinancas.Text), adCmdStoredProc)
                           With rstLancamentosParciais
                                  If .RecordCount > 0 Then Let ValorParcial = IIf(IsNull(!Total), 0, !Total)
                           End With
                           
                           'Comparar valores entre financeiro e parciais
                           If ValorParcial = ValorDoTitulo Then
                                    With rstContas
                                           !ValorParcial = CDbl(ValorParcial)
                                           !ValorPago = CDbl(ValorParcial)
                                           !DataPagamento = Format(Date, cMaskDateFour)
                                           !ID_Conta = comBancos.id
                                           !Objeto = "Pagamento Parcial"
                                           !FlagStatus = True
                                           .Update
                                    End With
                           Else
                                    With rstContas
                                           !ValorParcial = CDbl(ValorParcial)
                                           .Update
                                    End With
                           End If
                           
                           'Fechando tabelas e conexões
                           'rstFinanceiro.Close
                           'Set rstFinanceiro = Nothing
                           rstLancamentosParciais.Close
                           Set rstLancamentosParciais = Nothing
                           Set cmdLancamentosParciais = Nothing
                           txtParcial.Text = Format(txtTotalPago.Text, cMaskCurrency)
                           txtAutomaticoParcial.Text = txtIDFinancas.Text  'TxtID
                           
                           'SToLoad
                           
                           FrameLancamentoParcial.Visible = False
           
GoSToSave:
          S_EndOFMessage
          Exit Sub
          
errGoSToSaveLancamentoParcial:
        
         S_EndOFMessage
End Sub
Private Sub SCombos()
        S_Message "Carregando clientes..."
                  If pFinanceiroOperation Then
                      Let SqlView = "Select Cadastro_Clientes.ID_Cliente, Cadastro_Clientes." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & _
                                                   " FROM Cadastro_Clientes Where ((Cadastro_Clientes.FlagExclusao)=False) and" & _
                                                   " Cadastro_Clientes!ID_Empresa = " & EmpresaID & " " & _
                                                   "Order By Cadastro_Clientes.Nome "
                  Else
                      Let SqlView = "Select Cadastro_Fornecedor.ID_Fornecedor, Cadastro_fornecedor." & IIf(IniToShowNameShotCut, "Apelido", "Nome") & _
                                                   " FROM Cadastro_fornecedor Where ((Cadastro_fornecedor.FlagExclusao)=False)" & _
                                                   " Order by Cadastro_fornecedor.Nome"
                      
                  End If
                  rstEstabelecimento.Open SqlView, CnnConexao, adOpenKeyset, adCmdTable
                  With rstEstabelecimento
                      If .RecordCount > 0 Then
                         .MoveLast: .MoveFirst
                         comEstabelecimento.DataArray = .GetRows(.RecordCount)
                      End If
                      .Close
                      Set rstEstabelecimento = Nothing
                  End With
                                                 
       S_Message "Carregando SubGrupo..."
                Dim rstCombo As New ADODB.Recordset
                Dim cmdCombo As New ADODB.Command
                
                Set cmdCombo.ActiveConnection = CnnConexao
                    cmdCombo.CommandText = IIf(EmpresaCNPJ = "35.343.585/0001-27", "SPReturn_GruposESubGrupos_Code", "SPReturn_GruposESubGrupo")
                Set rstCombo = cmdCombo.Execute(, Array(IIf(pFinanceiroOperation, True, False)), adCmdStoredProc)
                With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comSubGrupo.DataArray = .GetRows(.RecordCount)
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
                       comBancos.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstCombo = Nothing
                    Set cmdCombo = Nothing
                 End With
                         
            S_Message "Carregando Tipo de Documentos..."
               Let SqlView = "Select * From Tabela_TipoDocumento Where Tabela_TipoDocumento.FlagExclusao=False Order By Tabela_TipoDocumento.Descricao"
               rstCombo.Open SqlView, CnnConexao, adOpenKeyset, adCmdTable
               With rstCombo
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComTipoDocumento.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstCombo = Nothing
               End With
                    
               
               Set cmdCombo.ActiveConnection = CnnConexao
                   cmdCombo.CommandText = "Pesquisa_FormaPagamentoFinanceiro"
               Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
               With rstCombo
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComFormaPagamento.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstCombo = Nothing
                    Set cmdCombo = Nothing
               End With
               
               Set cmdCombo.ActiveConnection = CnnConexao
                   cmdCombo.CommandText = "Pesquisa_FormaPagamentoFinanceiro"
               Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
               With rstCombo
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComboFormaDePagamento.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstCombo = Nothing
                    Set cmdCombo = Nothing
               End With
        S_EndOFMessage
End Sub


Private Function FFinancas(argFields As String) As Boolean
        On Error GoTo errGoFFinancas

        Dim Flag As Boolean
        Dim FlagWho As Boolean
        
        Let Flag = True
        
        Select Case argFields
               Case "Estabelecimento"
                      If comEstabelecimento.id = 0 Then
                         S_ErroBox IIf(pFinanceiroOperation, "Cliente", "Fornecedor") & " não informado...", _
                                   "Informe o " & IIf(pFinanceiroOperation, "Cliente", "Fornecedor"), _
                                   "Validação de Campos"
                         Flag = False
                      End If
                      If comEstabelecimento.id <> IDEstabelecimento And txtPedido <> vbNullString And pFinanceiroOperation Then
                         comEstabelecimento.id = IDEstabelecimento
                         S_ErroBox "Lançamento Gerado por Fatura ...", _
                                   "O Cliente não pode ser alterado ", _
                                   "Validação de Campos"
                      
                      
                      End If
               Case "TipoDocumento"
                      If ComTipoDocumento.id = 0 Then
                         S_ErroBox "Tipo de Documento não informado...", _
                                   "Informe o Tipo de Documento", _
                                   "Validação de Campos"
                         Flag = False
                      End If
               Case "Grupos"
                      If comSubGrupo.id = 0 Then
                         S_ErroBox "SubGrupo não informado...", _
                                   "Informe o SUBGRUPO que esta(rá) " & IIf(pFinanceiroOperation, "Recebendo", "Pagando"), _
                                   "Validação de Campos"
                         Flag = False
                      End If
               Case "Previsao"
                      If Trim(actPrevisao.Text) = vbNullString Then actPrevisao.Text = actVencimento.Text
               Case "Documento"
                      If Trim(txtDocumento.Text) = vbNullString Then
                         S_ErroBox "Documento não informado...", _
                                       "Informe o DOCUMENTO que esta(rá) " & IIf(pFinanceiroOperation, "Recebendo", "Pagando"), _
                                       "Validação de Campos"
                         Flag = False
                      End If
                      'Se for Receita Verifica
'                      If pFinanceiroOperation Then
'                            'verificar se este documento já está lançado
'                            Dim rstConsisteDocumento As New ADODB.Recordset
'                            Dim cmdConsisteDocumento As New ADODB.Command
'
'                            Set cmdConsisteDocumento.ActiveConnection = CnnConexao
'                            cmdConsisteDocumento.CommandText = "SPReturn_ConsisteDocumento"
'                            'Set rstConsisteDocumento = cmdConsisteDocumento.Execute(, Array(txtDocumento.Text, IIf(pFinanceiroOperation, 1, 0)), adCmdStoredProc)
'                            Set rstConsisteDocumento = cmdConsisteDocumento.Execute(, Array(txtDocumento.Text, IIf(pFinanceiroOperation, True, False)), adCmdStoredProc)
'                            With rstConsisteDocumento
'                                     If .RecordCount > 0 Then
'                                        If !ID_Financas <> txtIDFinancas.Text Then
'                                           S_ErroBox "Este Documento já foi informado em outro lançamento.", _
'                                                     "O campo documento deve ser unico", _
'                                                     "Validação de Campos"
'                                           Flag = False
'                                        End If
'                                     End If
'                                     .Close
'                                     Set rstConsisteDocumento = Nothing
'                                     Set cmdConsisteDocumento = Nothing
'                            End With
'                        End If
              Case "NotaFiscal"
                      If Trim(TxtNotaFiscal.Text) = vbNullString Then
                         S_ErroBox "Nota Fiscal não informado...", _
                                       "Informe a Nota Fiscal que esta(rá) " & IIf(pFinanceiroOperation, "Recebendo", "Pagando"), _
                                       "Validação de Campos"
                         Flag = False
                      End If
                      'Se for Receita Verifica
'                      If pFinanceiroOperation Then
'                            'verificar se este documento já está lançado
'                            Dim rstConsisteNota As New ADODB.Recordset
'                            Dim cmdConsisteNota As New ADODB.Command
'
'                            Set cmdConsisteNota.ActiveConnection = CnnConexao
'                            cmdConsisteNota.CommandText = "SPReturn_ConsisteNota"
'                            Set rstConsisteNota = cmdConsisteNota.Execute(, Array(txtNotaFiscal.Text, IIf(pFinanceiroOperation, True, False)), adCmdStoredProc)
'                            With rstConsisteNota
'                                     If .RecordCount > 0 Then
'                                        If !ID_Financas <> txtIDFinancas.Text Then
'                                           S_ErroBox "Esta Nota Fiscal já foi informada em outro lançamento.", _
'                                                     "O campo Nota Fiscal deve ser unico", _
'                                                     "Validação de Campos"
'                                           Flag = False
'                                        End If
'                                     End If
'                                     .Close
'                                     Set rstConsisteNota = Nothing
'                                     Set cmdConsisteNota = Nothing
'                            End With
'                        End If
               Case "Valor"
                      If CDbl(txtValor.Text) = 0 Then
                         S_ErroBox "Valor não informado...", _
                                       "Informe o VALOR que esta(rá) " & IIf(pFinanceiroOperation, "Recebendo", "Pagando"), _
                                       "Validação de Campos"
                         Flag = False
                      Else
                          txtValor.Text = Format(txtValor.Text, cMaskCurrency)
                      End If

                     If CDbl(txtValor.Text) <> ValorLancto And txtPedido.Text <> vbNullString Then
                         S_ErroBox "Lançamento Gerado por Fatura ...", _
                                   "Valor não pode ser alterado", _
                                   "Validação de Campos"
                         Flag = False
                         txtValor.Text = ValorLancto
                     End If

                      
               Case "Vencimento"
                      With actVencimento
                             If Trim(.Text) = vbNullString Then
                                S_ErroBox "Data de Vencimento não informada...", _
                                              "Informe a Data de VENCIMENTO do documento que esta(rá) " & IIf(pFinanceiroOperation, "Recebendo", "Pagando"), _
                                              "Validação de Campos"
                                Flag = False
                             Else
                                ' final de semana
                               ' If Is_Holidays(.Text) Then
                               '    If IniHolidayAfter Then
                               '       .Text = F_NewDate(.Text, "+")
                               '    ElseIf IniHolidayBefore Then
                               '            .Text = F_NewDate(.Text, "-")
                               '    ElseIf IniHolidayToAccept Then
                               '            Flag = True
                               '    End If
                               'ElseIf Is_EndOFWeek(.Text) Then
                               '        If MsgBox("Final de Semana..." & vbCrLf & "A data informada está num Final de Semana, Deseja aceitar mesmo assim ?", _
                               '                      vbYesNo + vbInformation + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                               '                      "Validação de Datas") = vbNo Then
                               '           ' final de semana
                               '           If IniHolidayAfter Then
                               '              .Text = F_EndOFWeek(.Text, "+")
                               '           ElseIf IniHolidayBefore Then
                               '                   .Text = F_EndOFWeek(.Text, "-")
                               '           ElseIf IniHolidayToAccept Then
                               '                   Flag = True
                               '           End If
                               '        End If
                               'End If
                           End If
                    End With
               Case "ValorPago"
                      If CDbl(txtValorPago.Text) = 0 And actPagamento.Text <> vbNullString Then
                         S_ErroBox "Valor Pago não informado...", _
                                   "Informe o VALOR PAGO que esta(rá) " & IIf(pFinanceiroOperation, "Recebendo", "Pagando"), _
                                   "Validação de Campos"
                         Flag = False
                         FlagWho = True
                      ElseIf CDbl(txtValorPago.Text) <> 0 And actPagamento.Text = vbNullString Then
                             S_ErroBox "Não foi informado a data de pagamento...", _
                                       "Informe uma data de pagamento.", _
                                       "Validação de Campos"
                             Flag = False
                             FlagWho = False
                      Else
                          txtValorPago.Text = Format(txtValorPago.Text, cMaskCurrency)
                          'If txtValorPago.Text > 0 And txtValorPago.Text <> txtTotal.Text Then
                          '    S_ErroBox "Valor " & IIf(pFinanceiroOperation, "Recebido", "Pago") & " diferente do valor do lançamento..", _
                          '             "Informe o valor " & IIf(pFinanceiroOperation, "Recebido", "Pago") & " correto.", _
                          '             "Validação de Campos"
                          '   Flag = False
                          'End If
                      End If
               Case "Pagamento"
                      With actPagamento
                              If Trim(.Text) <> vbNullString Then
                                 ' final de semana
                                 If Is_Holidays(.Text) Then
                                    If IniHolidayAfter Then
                                       .Text = F_NewDate(.Text, "+")
                                    ElseIf IniHolidayBefore Then
                                            .Text = F_NewDate(.Text, "-")
                                    ElseIf IniHolidayToAccept Then
                                            Flag = True
                                    End If
                                End If
                            End If
                    End With
               Case "Banco"
                    If comBancos.id = 0 And actPagamento.Text <> vbNullString Then
                       S_ErroBox "Não foi informado o banco...", _
                                 "Informe o banco que deseja usar...", _
                                 "Validação de Campos."
                       Flag = False
                    End If
              Case "Data"
                    If Trim(ActiveDateParcelamento.Text) = vbNullString Then
                        S_ErroBox "Data ficou branca (Vazia).", _
                                      "Informe uma data válida.", _
                                      "Validação de Campos"
                        Let Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case argFields
                    Case "Estabelecimento": comEstabelecimento.SetFocus
                    Case "Grupos": comSubGrupo.SetFocus
                    Case "Documento": txtDocumento.SetFocus
                    Case "Valor": txtValor.SetFocus
                    Case "Vencimento": actVencimento.SetFocus
                    Case "ValorPago"
                         If FlagWho Then
                            txtValorPago.SetFocus
                         Else
                           actPagamento.SetFocus
                         End If
                    Case "Pagamento": actPagamento.SetFocus
                    Case "Banco": comBancos.SetFocus
                    Case "Data": ActiveDateParcelamento.Visible = True: ActiveDateParcelamento.SetFocus
                             
           End Select
        End If
        FFinancas = Flag
        Exit Function
        
errGoFFinancas:
        S_EndOFMessage
End Function

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SGrades(argDateIs As Date, argWhat As Integer, argFlag As Boolean)

On Error GoTo ErrorSgrades

          Dim rstFinancasHoje As New ADODB.Recordset
          Dim rstFinancasAmanha As New ADODB.Recordset
          
          Dim SqlViewFinancasHojePeloVencimento As String
          Dim SqlViewFinancasHojePelaPrevisao As String
          Dim SqlViewFinancasAmanhaPeloVencimento As String
          Dim SqlViewFinancasAmanhaPelaPrevisao As String
          
          
          LabelHoje.Caption = " " & Format(argDateIs, cMaskDateFour)
          LabelAmanha.Caption = " " & Format(argDateIs + 1, cMaskDateFour)

          S_Message "Carregando os lançamentos..."
                           Let SqlViewContas = "Select * From Financeiro_Financas " & _
                                               "Where (((Financeiro_Financas.FlagOperacao)=" & IIf(pFinanceiroOperation, "True", "False") & ") and ((Financeiro_Financas.FlagExclusao)=False)) and Financeiro_Financas.FlagCancelado = False"
                                                        
                           Select Case argWhat
                                     Case 0 'Todos
                                            If argFlag Then
                                                Let SqlViewFinancasHojePeloVencimento = "Select * From Financeiro_Financas, Vendas_Orcamentos.Situacao, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & _
                                                                                        " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ")" & _
                                                                                        "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                        " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                        " and Financeiro_Financas.DataVencimento=#" & Format(argDateIs, cMaskDateSql) & _
                                                                                        "# and Financeiro_Financas.FlagExclusao=False  " & _
                                                                                        "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                        "Order By Financeiro_Financas.DataVencimento"
                                                Let SqlViewFinancasAmanhaPeloVencimento = "Select * From Financeiro_Financas, Vendas_Orcamentos.Situacao, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & _
                                                                                          " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ")" & _
                                                                                          "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                          " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                          " and Financeiro_Financas.DataVencimento=#" & Format(argDateIs + 1, cMaskDateSql) & _
                                                                                          "# and Financeiro_Financas.FlagExclusao=False " & _
                                                                                          "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                          "Order By Financeiro_Financas.DataVencimento"
                                            Else
                                                Let SqlViewFinancasHojePelaPrevisao = "Select * From Financeiro_Financas " & _
                                                                                                     "Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                                     " and Financeiro_Financas.DataPrevisao=#" & Format(argDateIs, cMaskDateSql) & _
                                                                                                     "# and Financeiro_Financas.FlagExclusao=False " & _
                                                                                                     "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                     "Order By Financeiro_Financas.DataPrevisao"
                                                Let SqlViewFinancasAmanhaPelaPrevisao = "Select * From Financeiro_Financas " & _
                                                                                                          "Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                                          " and Financeiro_Financas.DataPrevisao=#" & Format(argDateIs + 1, cMaskDateSql) & _
                                                                                                          "# and Financeiro_Financas.FlagExclusao=False " & _
                                                                                                          "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                          "Order By Financeiro_Financas.DataPrevisao"
                                            End If
                                     Case 1 'Recebidos/Pagos
                                            If argFlag Then
                                                Let SqlViewFinancasHojePeloVencimento = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, DataPrevisao, Financeiro_Financas.Valor, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                                    " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ") " & _
                                                                     "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                                         " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                                         " AND Financeiro_Financas.DataVencimento=#" & Format(argDateIs, cMaskDateSql) & _
                                                                                                         "# AND Financeiro_Financas.FlagExclusao=False " & _
                                                                                                         "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                         "  and Financeiro_Financas.ValorPago>0 " & _
                                                                                                         "Order By Financeiro_Financas.DataVencimento"
                                                Let SqlViewFinancasAmanhaPeloVencimento = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, DataPrevisao, Financeiro_Financas.Valor, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                                    " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ") " & _
                                                                     "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                                              " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                                              " and Financeiro_Financas.DataVencimento=#" & Format(argDateIs + 1, cMaskDateSql) & _
                                                                                                              "# and Financeiro_Financas.FlagExclusao=False " & _
                                                                                                              "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                              "  and Financeiro_Financas.ValorPago>0 " & _
                                                                                                              "Order By Financeiro_Financas.DataVencimento"
                                            Else
                                                Let SqlViewFinancasHojePelaPrevisao = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, DataPrevisao, Financeiro_Financas.Valor, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao,  " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                                    " FROM Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & _
                                                                     "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                                     " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                                     " and Financeiro_Financas.DataPrevisao=#" & Format(argDateIs, cMaskDateSql) & _
                                                                                                     "# and Financeiro_Financas.FlagExclusao=False " & _
                                                                                                     "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                     "AND Financeiro_Financas.ValorPago>0 " & _
                                                                                                     "Order By Financeiro_Financas.DataPrevisao"
                                                Let SqlViewFinancasAmanhaPelaPrevisao = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, DataPrevisao, Financeiro_Financas.Valor, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao,  " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                                    " FROM Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & _
                                                                     "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                                          " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                                          " and Financeiro_Financas.DataPrevisao=#" & Format(argDateIs + 1, cMaskDateSql) & _
                                                                                                          "# and Financeiro_Financas.FlagExclusao=False " & _
                                                                                                          "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                          "  and Financeiro_Financas.ValorPago>0 " & _
                                                                                                          "Order By Financeiro_Financas.DataPrevisao"
                                            End If
                                     Case 2 'a receber/ a Pagar
                                            If argFlag Then
                                                Let SqlViewFinancasHojePeloVencimento = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, DataPrevisao, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                                    " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ")" & _
                                                                                             "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                        " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                        " AND Financeiro_Financas.DataVencimento=#" & Format(argDateIs, cMaskDateSql) & _
                                                                                        "# AND Financeiro_Financas.FlagExclusao=False " & _
                                                                                        "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                        "  and Financeiro_Financas.ValorPago=0 " & _
                                                                                        "Order By Financeiro_Financas.DataVencimento"
                                                Let SqlViewFinancasAmanhaPeloVencimento = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, DataPrevisao, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                                                          " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ")" & _
                                                                                           "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                                              " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                                              " and Financeiro_Financas.DataVencimento=#" & Format(argDateIs + 1, cMaskDateSql) & _
                                                                                                              "# and Financeiro_Financas.FlagExclusao=False " & _
                                                                                                              "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                              "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                              "  AND Financeiro_Financas.ValorPago=0 " & _
                                                                                                              "Order By Financeiro_Financas.DataVencimento"
                                            Else
                                                Let SqlViewFinancasHojePelaPrevisao = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, DataPrevisao, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                                                      " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ")" & _
                                                                                                              "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                                     " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                                     " and Financeiro_Financas.DataPrevisao=#" & Format(argDateIs, cMaskDateSql) & _
                                                                                                     "# and Financeiro_Financas.FlagExclusao=False " & _
                                                                                                     "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                     "  and Financeiro_Financas.ValorPago=0 " & _
                                                                                                     "Order By Financeiro_Financas.DataPrevisao"
                                                Let SqlViewFinancasAmanhaPelaPrevisao = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro,DataPrevisao,  Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                                    " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ")" & _
                                                                     "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                                          " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                                          " and Financeiro_Financas.DataPrevisao=#" & Format(argDateIs + 1, cMaskDateSql) & _
                                                                                                          "# and Financeiro_Financas.FlagExclusao=False " & _
                                                                                                          "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                          "  and Financeiro_Financas.ValorPago=0 " & _
                                                                                                          "Order By Financeiro_Financas.DataPrevisao"
                                            End If
                                     Case 3 'em aberto
                                            If argFlag Then
                                                Let SqlViewFinancasHojePeloVencimento = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.FlagStatus, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, DataPrevisao, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                                    " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ") " & _
                                                                                               " LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                                         " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                                         " and Financeiro_Financas.FlagExclusao=False " & _
                                                                                                         " and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                         " Order By Financeiro_Financas.DataVencimento"
                                                Let SqlViewFinancasAmanhaPeloVencimento = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, DataPrevisao, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                                                          " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ")" & _
                                                                                          " LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                                              " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                                              " and Financeiro_Financas.FlagExclusao=False " & _
                                                                                                              " and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                              " and Financeiro_Financas.ValorPago = 0 " & _
                                                                                                              " Order By Financeiro_Financas.DataVencimento"
                                            Else
                                                Let SqlViewFinancasHojePelaPrevisao = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, DataPrevisao, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                                    " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ")" & _
                                                                    " LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                                     " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                                     " and Financeiro_Financas.FlagExclusao=False " & _
                                                                                                     "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                     "Order By Financeiro_Financas.DataPrevisao"
                                                Let SqlViewFinancasAmanhaPelaPrevisao = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, DataPrevisao, Financeiro_Financas.Valor - Financeiro_Financas.ValorParcial as Valor,  Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                                    " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ")" & _
                                                                    " LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                                                          " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                                                          " AND Financeiro_Financas.FlagExclusao=False " & _
                                                                                                          "  and Financeiro_Financas.FlagCancelado = False " & _
                                                                                                          " and Financeiro_Financas.ValorPago = 0 " & _
                                                                                                          "Order By Financeiro_Financas.DataPrevisao"
                                            End If
                            End Select
                                                      
            S_Message "Estabelecendo comunicação com o servidor.."
'                           rstContas.Close
'                           rstContas.Open SqlViewContas, CnnConexao, adOpenKeyset, adCmdTable
'                           rstfContasHoje.Close
'                           rstContasHoje.Open SqlViewContasHoje, CnnConexao, adOpenKeyset, adCmdTable
'                           rstContasAmanha.Close
'                           rstContasAmanha.Open SqlViewContasAmanha, CnnConexao, adOpenKeyset, adCmdTable

                           rstFinancasHoje.Open IIf(OptionButtonCalendario(0).Value, SqlViewFinancasHojePeloVencimento, SqlViewFinancasHojePelaPrevisao), CnnConexao, adOpenStatic, adLockReadOnly
                           rstFinancasAmanha.Open IIf(OptionButtonCalendario(0).Value, SqlViewFinancasAmanhaPeloVencimento, SqlViewFinancasAmanhaPelaPrevisao), CnnConexao, adOpenStatic, adLockReadOnly
                           With MonthViewContas
                                  .DataChanged = True
                                  .SetFocus
                           End With
                           
            With FrameFinancas(0)
                  .Left = 0: .Visible = False
            End With
            
            Rem *** CARREGAR A GRADE ***
            Dim TotalHoje As Currency
            Dim TotalAmanha As Currency
            Dim intX As Integer
            
            LabelTotalHoje.Caption = "0,00"
            LabelTotalAmanha.Caption = "0,00"
            
            S_Message "Cria o cabecalho..."
                            With ListViewHoje
                                   .ColumnHeaders.Clear
                                   .ListItems.Clear
                                   .ColumnHeaders.Add , , "ID", 0
                                   .ColumnHeaders.Add , , "Vencimento", 1300, lvwColumnLeft
                                   .ColumnHeaders.Add , , "Data", 1200, lvwColumnLeft
                                   .ColumnHeaders.Add , , "Documento", 1300, lvwColumnLeft
                                   .ColumnHeaders.Add , , "Valor", 1200, lvwColumnRight
                                   .ColumnHeaders.Add , , IIf(pFinanceiroOperation, "Cliente", "Fornecedor"), 3500, lvwColumnLeft
                            End With
                            
                            With ListViewAmanha
                                   .ColumnHeaders.Clear
                                   .ListItems.Clear
                                   .ColumnHeaders.Add , , "ID", 0
                                   .ColumnHeaders.Add , , "Vencimento", 1300, lvwColumnLeft
                                   .ColumnHeaders.Add , , "Data", 1200, lvwColumnLeft
                                   .ColumnHeaders.Add , , "Documento", 1300, lvwColumnLeft
                                   .ColumnHeaders.Add , , "Valor", 1200, lvwColumnRight
                                   .ColumnHeaders.Add , , IIf(pFinanceiroOperation, "Cliente", "Fornecedor"), 3500, lvwColumnLeft
                            End With
                           
                            With rstFinancasHoje
                                   If .RecordCount > 0 Then
                                        .MoveLast
                                        .MoveFirst
                                        Colunas = ListViewHoje.ColumnHeaders.Count
                                        CountCores = 0
                                        Do While Not .EOF
                                                    CountCores = CountCores + 1
                                                    Set LiContasHojeID = ListViewHoje.ListItems.Add(, "ID" & Str(!ID_Financas), !ID_Financas)
                                                    LiContasHojeID.SubItems(1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                                    LiContasHojeID.SubItems(2) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                                    LiContasHojeID.SubItems(3) = IIf(IsNull(!Documento), vbNullString, !Documento)
                                                    LiContasHojeID.SubItems(4) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                                    LiContasHojeID.SubItems(5) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                    Let TotalHoje = TotalHoje + IIf(IsNull(!Valor), 0, !Valor)
                                                    If pFinanceiroOperation Then
                                                            If !Situacao = "ENCERRADO" And Not !FlagStatus Then
                                                                For X = 1 To Colunas - 1
                                                                    ListViewHoje.ListItems(CountCores).ListSubItems(X).ForeColor = RGB(255, 69, 0) ' RGB(255, 140, 0)
                                                                Next
                                                            End If
                                                    End If
                                                    .MoveNext
                                         Loop
                                    End If
                       End With
                       LabelTotalHoje.Caption = Format(TotalHoje, cMaskCurrency)
                       rstFinancasHoje.Close
                       Set rstFinancasHoje = Nothing
                       
                       With rstFinancasAmanha
                              If .RecordCount = 0 Then GoTo GoSListViewGrades
                              .MoveLast
                              .MoveFirst
                              CountCores = 0
                              Do While Not .EOF
                                          CountCores = CountCores + 1
                                          Set LiContasAmanhaID = ListViewAmanha.ListItems.Add(, "ID" & Str(!ID_Financas), !ID_Financas)
                                          LiContasAmanhaID.SubItems(1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                          LiContasAmanhaID.SubItems(2) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                          LiContasAmanhaID.SubItems(3) = IIf(IsNull(!Documento), vbNullString, !Documento)
                                          LiContasAmanhaID.SubItems(4) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                          LiContasAmanhaID.SubItems(5) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                          Let TotalAmanha = TotalAmanha + IIf(IsNull(!Valor), 0, !Valor)
                                          If pFinanceiroOperation Then
                                                If !Situacao = "ENCERRADO" And Not !FlagStatus Then
                                                      For X = 1 To Colunas - 1
                                                          ListViewAmanha.ListItems(CountCores).ListSubItems(X).ForeColor = RGB(255, 69, 0)
                                                      Next
                                                End If
                                          End If
                                          .MoveNext
                                Loop
                     End With
                     LabelTotalAmanha.Caption = Format(TotalAmanha, cMaskCurrency)
                     rstFinancasAmanha.Close
                     Set rstFinancasAmanha = Nothing
            
GoSListViewGrades:
              S_EndOFMessage
              
ErrorSgrades:
             S_EndOFMessage
End Sub
Private Sub STituloGrade()
          With MSHFlexGridParcelamento
                 .Clear: .Rows = 2: .Cols = 7
                 .Row = 0: .Col = 0: .Text = vbNullString: .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                               .Col = 1: .Text = vbNullString: .ColWidth(1) = 0: .ColAlignment(1) = flexAlignCenterCenter
                               .Col = 2: .Text = "Condição": .ColWidth(2) = 1500: .ColAlignment(2) = flexAlignLeftCenter: .CellFontBold = True
                               .Col = 3: .Text = "Nº Cheque": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignRightCenter: .CellFontBold = True
                               .Col = 4: .Text = "Valor": .ColWidth(4) = 1000: .ColAlignment(4) = flexAlignRightCenter: .CellFontBold = True
                               .Col = 5: .Text = "Data": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignCenterCenter: .CellFontBold = True
                               .Col = 6: .Text = "Observação": .ColWidth(6) = 2460: .ColAlignment(6) = flexAlignLeftCenter: .CellFontBold = True
                 .Row = 1
          End With
End Sub
Private Sub SToNew()
        On Error GoTo errGoSToNew

        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                        Next
                        FlagPrecisaSalvar = False
                        comEstabelecimento.id = 0
                        comSubGrupo.id = 0
                        ComTipoDocumento.id = 9
                        actRegistro.Text = Date
                        actVencimento.Text = Date
                        ActDataProtesto.Text = vbNullString
                        actPrevisao.Text = vbNullString
                        actPagamento.Text = vbNullString
                        txtParcial.Text = 0
                        txtValor.Text = vbNullString
                        txtValorPago.Text = 0
                        txtIDFinancas.Tag = vbNullString
                        txtTotal.Text = 0
                        
                        STituloGradeReplicar
                        
                        S_ShotCutKeyBaseboard rstContas.AbsolutePosition, rstContas.RecordCount, Me
                        Let FlagCalendario = False
                        LabelFinancas(0).Caption = IIf(pFinanceiroOperation, "Cliente:", "Fornecedor:")
                        FrameFinancas(2).Enabled = True
                        FrameFinancas(7).Visible = False
                        FrameFinancas(5).Visible = False
                        FrameFinancas(2).Visible = True
                        FrameFinancas(1).Visible = True
                        FrameFinancas(1).Enabled = True
                        FlagReplicarON = False
                        txtStatus.Caption = IIf(pFinanceiroOperation, "A RECEBER", "A PAGAR")
                        FrameFinancas(0).Visible = True
                        'comEstabelecimento.SetFocus
                        
        Let lSave = False
        S_EndOFMessage
        Exit Sub

errGoSToNew:
   
    S_EndOFMessage
End Sub

Private Sub SListViewGrades()
        Dim TotalHoje As Currency
        Dim TotalAmanha As Currency
        
        LabelTotalHoje.Caption = "0,00"
        LabelTotalAmanha.Caption = "0,00"
        
        S_Message "Cria o cabecalho..."
                        With ListViewHoje
                               .ColumnHeaders.Clear
                               .ListItems.Clear
                               .ColumnHeaders.Add , , "ID", 0
                               .ColumnHeaders.Add , , "Vencimento", 1300, lvwColumnLeft
                               .ColumnHeaders.Add , , "Data", 1200, lvwColumnLeft
                               .ColumnHeaders.Add , , "Documento", 1300, lvwColumnLeft
                               .ColumnHeaders.Add , , "Valor", 1300, lvwColumnRight
                               .ColumnHeaders.Add , , IIf(pFinanceiroOperation, "Cliente", "Fornecedor"), 3300, lvwColumnLeft
                        End With
                        
                        With ListViewAmanha
                               .ColumnHeaders.Clear
                               .ListItems.Clear
                               .ColumnHeaders.Add , , "ID", 0
                               .ColumnHeaders.Add , , "Vencimento", 1300, lvwColumnLeft
                               .ColumnHeaders.Add , , "Data", 1200, lvwColumnLeft
                               .ColumnHeaders.Add , , "Documento", 1300, lvwColumnLeft
                               .ColumnHeaders.Add , , "Valor", 1200, lvwColumnRight
                               .ColumnHeaders.Add , , IIf(pFinanceiroOperation, "Cliente", "Fornecedor"), 3300, lvwColumnLeft
                        End With
                       CountCores = 0
                        With rstContasHoje
                               If .RecordCount > 0 Then
                                    .MoveLast
                                    .MoveFirst
                                    Colunas = ListViewHoje.ColumnHeaders.Count
                                    Do While Not .EOF
                                                CountCores = CountCores + 1
                                                Set LiContasHojeID = ListViewHoje.ListItems.Add(, "ID" & Str(!ID_Financas), !ID_Financas)
                                                LiContasHojeID.SubItems(1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                                LiContasHojeID.SubItems(2) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                                LiContasHojeID.SubItems(3) = IIf(IsNull(!Documento), vbNullString, !Documento)
                                                LiContasHojeID.SubItems(4) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                                LiContasHojeID.SubItems(5) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                If !Situacao = "ENCERRADO" And Not !FlagStatus Then
                                                        For X = 1 To Colunas - 1
                                                            ListViewHoje.ListItems(CountCores).ListSubItems(X).ForeColor = RGB(255, 69, 0) ' RGB(255, 140, 0)
                                                        Next
                                                End If
                                                Let TotalHoje = TotalHoje + IIf(IsNull(!Valor), 0, !Valor)
                                        
                                                .MoveNext
                                     Loop
                                End If
                   End With
                   LabelTotalHoje.Caption = Format(TotalHoje, cMaskCurrency)
                   CountCores = 0
                   With rstContasAmanha
                          If .RecordCount = 0 Then GoTo GoSListViewGrades
                          .MoveLast
                          .MoveFirst
                          Do While Not .EOF
                                      CountCores = CountCores + 1
                                      Set LiContasAmanhaID = ListViewAmanha.ListItems.Add(, "ID" & Str(!ID_Financas), !ID_Financas)
                                      LiContasAmanhaID.SubItems(1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                      LiContasAmanhaID.SubItems(2) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                      LiContasAmanhaID.SubItems(3) = IIf(IsNull(!Documento), vbNullString, !Documento)
                                      LiContasAmanhaID.SubItems(4) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                      LiContasAmanhaID.SubItems(5) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                      If !Situacao = "ENCERRADO" And Not !FlagStatus Then
                                                For X = 1 To Colunas - 1
                                                    ListViewAmanha.ListItems(CountCores).ListSubItems(X).ForeColor = RGB(255, 69, 0) ' RGB(255, 140, 0)
                                                Next
                                      End If
                                      Let TotalAmanha = TotalAmanha + IIf(IsNull(!Valor), 0, !Valor)
                                       .MoveNext
                            Loop
                 End With
                 LabelTotalAmanha.Caption = Format(TotalAmanha, cMaskCurrency)
                        
GoSListViewGrades:
              S_EndOFMessage
End Sub

Private Sub actDataAtual_GotFocus()
          With actDataAtual
                 .SelLength = Len(actDataAtual.Text)
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub actDataAtual_KeyPress(KeyAscii As Integer)
          On Error GoTo errGoDataAtual
          
          If KeyAscii = vbKeyReturn Then SLancamentosDoDia IIf(Trim(actDataAtual.Text) = vbNullString, Date, actDataAtual.Text), 4
          
errGoDataAtual:
          S_EndOFMessage
End Sub

Private Sub actDataAtual_LostFocus()
          actDataAtual.BackColor = IniColorLostFocus
End Sub

Private Sub ActDataProtesto_GotFocus()
        With ActDataProtesto
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActDataProtesto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObjeto.SetFocus
End Sub

Private Sub ActDataProtesto_LostFocus()
         ActDataProtesto.BackColor = IniColorLostFocus
End Sub


Private Sub ActiveDateParcelamento_GotFocus()
          ActiveDateParcelamento.SelLength = Len(ActiveDateParcelamento.Text)
          ActiveDateParcelamento.BackColor = IniColorGoFocus
End Sub

Private Sub ActiveDateParcelamento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
            If FFinancas("Data") Then
               With MSHFlexGridParcelamento
                      .TextMatrix(.Row, 5) = Format(ActiveDateParcelamento.Text, cMaskDateFour)
                      ActiveDateParcelamento.Visible = False
                      .Col = 6: .SetFocus
               End With
            End If
         End If
End Sub

Private Sub ActiveDateParcelamento_LostFocus()
         ActiveDateParcelamento.BackColor = IniColorLostFocus
End Sub
Private Sub actPagamento_Change()
       lSave = False: S_Buttom "IO", lSave, Me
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
           If FFinancas("Pagamento") Then ComFormaPagamento.SetFocus
        End If
errGoDataPagamento:
          S_EndOFMessage
End Sub

Private Sub actPagamento_LostFocus()
        actPagamento.BackColor = IniColorLostFocus
End Sub

Private Sub actPrevisao_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub actPrevisao_GotFocus()
        With actPrevisao
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actPrevisao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFinancas("Previsao") Then ActDataProtesto.SetFocus
        End If
End Sub

Private Sub actPrevisao_LostFocus()
        actPrevisao.BackColor = IniColorLostFocus
End Sub

Private Sub actRegistro_Change()
        lSave = True: S_Buttom "IO", lSave, Me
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

Private Sub actVencimento_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub ActVencimento_GotFocus()
        With actVencimento
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActVencimento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFinancas("Vencimento") Then
                If actPrevisao.Text = vbNullString Then actPrevisao.Text = actVencimento.Text
                actPrevisao.SetFocus
           End If
        End If
End Sub

Private Sub ActVencimento_LostFocus()
        actVencimento.BackColor = IniColorLostFocus
End Sub

Private Sub cmdPesquisar_Click()
        If pFinanceiroOperation Then
            With ToolsSensitiveSearchCadastros
                  .PassVarWhoForm = Me.Name
                  .PassVarWhoField = "Clientes"
                  .Show
             
            End With
        Else
            With ToolsSensitiveSearchCadastros
                  .PassVarWhoForm = Me.Name
                  .PassVarWhoField = "Fornecedores"
                  .Show
             
            End With
        
        
        End If
End Sub

Private Sub comBancos_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             If FFinancas("Banco") Then txtValorPago.SetFocus
          End If
End Sub

Private Sub ComboFormaDePagamento_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             With MSHFlexGridParcelamento
                    .TextMatrix(.Rows - 1, 1) = ComboFormaDePagamento.id
                    .TextMatrix(.Rows - 1, 2) = ComboFormaDePagamento.Text
                    ComboFormaDePagamento.Visible = False
                    .Col = 3: .SetFocus
             End With
          End If
End Sub

Private Sub comEstabelecimento_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             If comEstabelecimento.id <> IDEstabelecimento And txtPedido <> vbNullString And pFinanceiroOperation Then comEstabelecimento.id = IDEstabelecimento
             
             If FFinancas("Estabelecimento") Then ComTipoDocumento.SetFocus
          Else
             If FChecaFatura Then KeyAscii = 0
          End If
End Sub

Private Sub ComFormaPagamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comBancos.SetFocus
End Sub

Private Sub CommandFinancas_Click(Index As Integer)
On Error Resume Next
          Dim NewDateNow As Date
          
          Select Case Index
                   Case 15
                           FrameFinancas(7).Visible = False
                   Case 14
                           If Trim(txtIDFinancas.Text) = vbNullString Then Exit Sub
                           With MSHFlexGridLancamentosParciais
                                  .Clear
                                  .Rows = 2: .Cols = 6
                                  
                                  .Row = 0: .Col = 0: .Text = "Condição": .ColWidth(0) = 1000: .ColAlignment(0) = flexAlignLeftCenter
                                                .Col = 1: .Text = "Cheque": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignCenterCenter
                                                .Col = 2: .Text = "Valor": .ColWidth(2) = 1200: .ColAlignment(2) = flexAlignRightCenter
                                                .Col = 3: .Text = "Data": .ColWidth(3) = 1000: .ColAlignment(3) = flexAlignCenterCenter
                                                .Col = 4: .Text = "": .ColWidth(4) = 900: .ColAlignment(4) = flexAlignCenterCenter
                                                .Col = 5: .Text = "Observação": .ColWidth(5) = 3000: .ColAlignment(5) = flexAlignLeftCenter
                                  .Row = 1
                           End With
                           
                           'Carregar os lançamentos parciais
                           Dim rstCarregarLancamentosParciais As New ADODB.Recordset
                           Dim cmdCarregarLancamentosParciais As New ADODB.Command
                           
                           Set cmdCarregarLancamentosParciais.ActiveConnection = CnnConexao
                           cmdCarregarLancamentosParciais.CommandText = "[SP_ListarOsLancamentosParciais]"
                           Set rstCarregarLancamentosParciais = cmdCarregarLancamentosParciais.Execute(, Array(txtIDFinancas.Text), adCmdStoredProc)
                           
                           With rstCarregarLancamentosParciais
                                  If .RecordCount > 0 Then
                                     .MoveLast: .MoveFirst
                                     
                                     Do While Not .EOF
                                                 MSHFlexGridLancamentosParciais.TextMatrix(MSHFlexGridLancamentosParciais.Rows - 1, 0) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                                 MSHFlexGridLancamentosParciais.TextMatrix(MSHFlexGridLancamentosParciais.Rows - 1, 1) = IIf(IsNull(!NroCheque), vbNullString, !NroCheque)
                                                 MSHFlexGridLancamentosParciais.TextMatrix(MSHFlexGridLancamentosParciais.Rows - 1, 2) = Format(IIf(IsNull(!ValorPago), "0", !ValorPago), cMaskCurrency)
                                                 MSHFlexGridLancamentosParciais.TextMatrix(MSHFlexGridLancamentosParciais.Rows - 1, 3) = IIf(IsNull(!data), vbNullString, Format(!data, cMaskDateFour))
                                                 If Not IsNull(!data) Then MSHFlexGridLancamentosParciais.TextMatrix(MSHFlexGridLancamentosParciais.Rows - 1, 4) = F_Week(!data, True)
                                                 MSHFlexGridLancamentosParciais.TextMatrix(MSHFlexGridLancamentosParciais.Rows - 1, 5) = IIf(IsNull(!Observacao), vbNullString, !Observacao)
                                                 MSHFlexGridLancamentosParciais.AddItem vbNullString
                                                 
                                                 .MoveNext
                                     Loop
                                  End If
                           End With
                           S_FlexColor RGB(223, 220, 220), RGB(255, 255, 255), MSHFlexGridLancamentosParciais
                           
                           rstCarregarLancamentosParciais.Close
                           Set rstCarregarLancamentosParciais = Nothing
                           Set cmdCarregarLancamentosParciais = Nothing
                           
                           With FrameFinancas(7)
                                  .Left = 120: .Top = 5400
                                  .Visible = True
                           End With
                           
                           With MSHFlexGridLancamentosParciais
                                  .Row = 1: .Col = 0: .SetFocus
                           End With
                   Case 12
                           FrameFinancas(1).Enabled = True
                           FrameFinancas(2).Enabled = True
                           'FrameFinancas(2).Visible = False
                           
                           comEstabelecimento.SetFocus
                   Case 10
                          Let pFlagParcelamento = True
                          If comBancos.id = 0 Then
                             S_ErroBox "Não existe nenhum Banco informado.", _
                                       "Informe um Banco para depositar o valor em questão.", _
                                       "Validação de campos"
                             comBancos.SetFocus
                             Exit Sub
                          End If
                          If CDbl(txtValor.Text) = 0 Then
                             S_ErroBox "Não existe Valor informado.", _
                                       "Informe um Valor para o lançamento.", _
                                       "Validação de campos"
                             txtValor.SetFocus
                          Else
                              If txtIDFinancas.Text = vbNullString Then SToSave
                              FinanceiroFinanceiro.Enabled = False
                              With FinanceiroFinanceiroParcelas
                                     .PassVarID = IIf(txtIDFinancas.Text = vbNullString, txtIDFinancas.Tag, txtIDFinancas.Text)
                                     .PassVarValor = txtValor.Text
                                     .PassContaID = comBancos.id
                                     .Show
                              End With
                          End If
                   Case 10
                           With FrameFinancas(2)
                                  .Left = 120
                                  .Visible = True
                           End With
                           txtValorPago.Text = Format(CDbl(txtValor.Text) - CDbl(txtParcial.Text), cMaskCurrency)
                           txtTotal.Text = Format(CDbl(txtValor.Text) - CDbl(txtParcial.Text), cMaskCurrency)
                           FrameFinancas(1).Enabled = False
                            'FrameFinancas(6).Visible = False

                           CommandFinancas(11).Enabled = True
                           CommandFinancas(12).Enabled = True
                           FrameFinancas(2).Enabled = True
                           comBancos.SetFocus
                   Case 7
                           STituloGradeReplicar
                           FrameFinancas(5).Visible = False
                   Case 6, 8
                          SToSave
                   Case 5 'Replicação
                          If Trim(ComboReplicar.Text) = vbNullString Then
                             S_ErroBox "Não poderá replicar sem a quantidade de vezes", _
                                           "Informe quantas vezes deseja replicar o lançamento.", _
                                           "Validação de Campos."
                             GoTo GoCommandFinancas
                          End If
                          If Trim(actVencimento.Text) = vbNullString Then
                             S_ErroBox "Não pode replicar sem a data de vencimento", _
                                           "Informe uma data de vencimento válida.", _
                                           "Validação de Campos."
                             GoTo GoCommandFinancas
                          End If
                          If Trim(txtValor.Text) = vbNullString Then
                             S_ErroBox "Não pode replicar sem o Valor", _
                                           "Informe um Valor válido.", _
                                           "Validação de Campos."
                             GoTo GoCommandFinancas
                          End If
                          
                          STituloGradeReplicar
                          Dim CountForReplicar As Integer
                          With MSHFlexGridReplicar
                                 Let NewDateNow = actVencimento.Text
                                 For CountForReplicar = 1 To ComboReplicar.Text
                                      .TextMatrix(.Rows - 1, 0) = F_Zero(CStr(CountForReplicar), 5)
                                      .TextMatrix(.Rows - 1, 1) = F_NewMonth(NewDateNow)  'IIf(CountForReplicar = 1, NewDateNow, F_NewMonth(NewDateNow))
                                      .TextMatrix(.Rows - 1, 2) = F_Week(F_NewMonth(NewDateNow), True)
                                      .TextMatrix(.Rows - 1, 3) = Format(txtValor.Text, cMaskCurrency)
                                      Let NewDateNow = .TextMatrix(.Rows - 1, 1)
                                      
                                      .AddItem vbNullString
                                 Next
                          End With
                          S_FlexColor RGB(223, 220, 220), RGB(255, 255, 255), MSHFlexGridReplicar
                          CommandFinancas(6).Visible = True
                          CommandFinancas(7).Visible = True
                          
                          With MSHFlexGridReplicar
                                 .Row = 1: .Col = 0: .SetFocus
                          End With
                          Let FlagReplicarON = True
                   Case 2
                           STituloGradeReplicar
'                   Case 1
'                           actDataAtual.Text = vbNullString
'                           SLancamentosDoDia Date, False
'                           With MSHFlexGridFinancas
'                                  .Row = 1: .Col = 1: .SetFocus
'                           End With
                   Case 0
                           Dim CadastrarEstabelecimento As String
                           Dim rstCadastro As New ADODB.Recordset
                           Dim ProximoCodigo As String
                           Dim IDAdicao As Integer
                           
                           Let ProximoCodigo = F_NextCode(IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor"), "Codigo")
                           CadastrarEstabelecimento = InputBox("Informe o nome do " & IIf(pFinanceiroOperation, "Cliente", "Fornecedor") & " que deseja Adicionar. " & vbCrLf & vbCrLf & _
                                                                              "Obs.: Para complementar os dados do " & IIf(pFinanceiroOperation, "Cliente", "Fornecedor") & " adicionado, vá ao Cadastro de " & IIf(pFinanceiroOperation, "Clientes", "Fornecedores") & ".", _
                                                                              "Adição Rápida de " & IIf(pFinanceiroOperation, "Clientes", "Fornecedores"))
                           If Trim(CadastrarEstabelecimento) <> vbNullString Then
                               If pFinanceiroOperation Then
                                  rstCadastro.Open "Select * From Cadastro_Clientes Where ((Cadastro_Clientes.FlagExclusao)=False)", CnnConexao, adOpenKeyset, adCmdTable
                                  With rstCadastro
                                         .AddNew
                                         !Codigo = ProximoCodigo
                                         !Nome = UCase(CadastrarEstabelecimento)
                                         .Update
                                         Let IDAdicao = !ID_Cliente
                                  End With
                               Else
                                  rstCadastro.Open "Select * From Cadastro_fornecedor Where ((Cadastro_fornecedor.FlagExclusao)=False)", CnnConexao, adOpenKeyset, adCmdTable
                                  With rstCadastro
                                         .AddNew
                                         !Codigo = ProximoCodigo
                                         !Nome = UCase(CadastrarEstabelecimento)
                                         .Update
                                         Let IDAdicao = !ID_Fornecedor
                                  End With
                               End If
                               
                               rstCadastro.Close
                               Set rstCadastro = Nothing
                               SCombos
                               comEstabelecimento.id = IDAdicao
                           End If
                           
                           comEstabelecimento.SetFocus
          End Select
          
GoCommandFinancas:
              S_EndOFMessage
End Sub

Private Sub CommandParcelamento_Click(Index As Integer)
        
        Select Case Index
                   Case 0: StosaveLancamentoParcial
                   Case 1: SToExcludeLancamentoParcial
                   Case 2: FrameLancamentoParcial.Visible = False
                   Case 3: SToReciboLancamentoParcial
          End Select
End Sub
Private Sub SToReciboLancamentoParcial()
           If Dir(IniPathStructureReport & "\Recibo_LancamentosParciais.rpt") = vbNullString Then
               S_ErroBox "Estrutura não localizada...", _
                             "A Estrutura do relatório não foi localizado no caminho <<" & IniPathStructureReport & ">>", _
                             "Validação de caminho..."
               Exit Sub
            End If
            
            S_Message "Carregando View do Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "\Recibo_LancamentosParciais.rpt")
                    Set pCrystalDatabase = pCrystalReport.Database
                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
    
            S_Message "Parametros redefinidos pelo sistema..."
                    S_ImpPreview
            
            S_ToDivideInLine F_ValueExtensive(CDbl(txtTotalPago.Text)), 58
            With pCrystalReport
                   .FormulaFields.GetItemByName("Valor").Text = "'" & Format(txtValorTotal.Text, cMaskCurrency) & "'"
                   .FormulaFields.GetItemByName("Quem").Text = "'Documento: " & FinanceiroFinanceiro.comEstabelecimento.Text & "'"
                   .FormulaFields.GetItemByName("ValorExtenso_I").Text = "'" & UCase(pExtensiveLineOne) & "'"
                   .FormulaFields.GetItemByName("ValorExtenso_II").Text = "'" & UCase(pExtensiveLineTwo) & "'"
                   .FormulaFields.GetItemByName("ObjetoDoRecibo_I").Text = "'Documento: " & FinanceiroFinanceiro.txtDocumento.Text & "'"
                   .FormulaFields.GetItemByName("ObjetoDoRecibo_II").Text = "'Deixa-se ciente que este recibo quitou apenas uma parte do valor intregal.'"
                   .FormulaFields.GetItemByName("ObjetoDoRecibo_III").Text = "'Do valor total de R$ " & FinanceiroFinanceiro.txtValor.Text & ", esta sendo quitada apenas R$ " & Format(txtValorTotal.Text, cMaskCurrency) & "'"
                   .FormulaFields.GetItemByName("DataExtensa").Text = "'" & F_DateExtense(Date) & "'"
                   .FormulaFields.GetItemByName("Assinatura").Text = "'Empresa'"
            End With
            ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
            ToolsIimpression.CRViewerRelatorios.ViewReport
            
            S_EndOFMessage
End Sub

Private Sub StoImprimirRecibo()
           If Dir(IniPathStructureReport & "\rtpReciboFinanceiro.rpt") = vbNullString Then
               S_ErroBox "Estrutura não localizada...", _
                             "A Estrutura do relatório não foi localizado no caminho <<" & IniPathStructureReport & ">>", _
                             "Validação de caminho..."
               Exit Sub
            End If
            
            S_Message "Carregando View do Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "\rtpReciboFinanceiro.rpt")
                    Set pCrystalDatabase = pCrystalReport.Database
                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
    
            S_Message "Parametros redefinidos pelo sistema..."
                    S_ImpPreview
            
            For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                pCrystalDatabaseTable.Location = IniPathDataBase
            Next
            pCrystalReport.RecordSelectionFormula = "{Financeiro_Financas.FlagExclusao}=False " & _
                                                    " and {Financeiro_Financas.ID_Financas} = " & txtIDFinancas.Text
            S_ToDivideInLine F_ValueExtensive(CDbl(txtValorPago.Text)), 150
            With pCrystalReport
                   .FormulaFields.GetItemByName("ValorPago").Text = "'" & Format(txtValorPago.Text, cMaskCurrency) & "'"
                    .FormulaFields.GetItemByName("Nome").Text = "'" & FinanceiroFinanceiro.comEstabelecimento.Text & "'"
                   .FormulaFields.GetItemByName("ValorExtenso").Text = "'" & Replace(UCase(pExtensiveLineOne), "*", "") & "'"
                   '.FormulaFields.GetItemByName("ValorExtenso_II").Text = "'" & UCase(pExtensiveLineTwo) & "'"
                   '.FormulaFields.GetItemByName("ObjetoDoRecibo_I").Text = "'Documento: " & FinanceiroFinanceiro.txtDocumento.Text & "'"
                   '.FormulaFields.GetItemByName("ObjetoDoRecibo_II").Text = "'Deixa-se ciente que este recibo quitou apenas uma parte do valor intregal.'"
                   '.FormulaFields.GetItemByName("ObjetoDoRecibo_III").Text = "'Do valor total de R$ " & FinanceiroFinanceiro.txtValor.Text & ", esta sendo quitada apenas R$ " & Format(txtValorTotal.Text, cMaskCurrency) & "'"
                   '.FormulaFields.GetItemByName("DataExtensa").Text = "'" & F_DateExtense(Date) & "'"
                   '.FormulaFields.GetItemByName("Assinatura").Text = "'Empresa'"
            End With
            ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
            ToolsIimpression.CRViewerRelatorios.ViewReport
            
            S_EndOFMessage
End Sub

Private Sub comSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFinancas("Grupos") Then actRegistro.SetFocus
        End If
End Sub


Private Sub ComTipoDocumento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFinancas("TipoDocumento") Then txtDocumento.SetFocus
        End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF2
                    If FrameFinancas(0).Visible Then SToCadastro
               Case vbKeyF4
                    SToReport
               Case vbKeyF5
                    If Shift = 1 Then
                       SToSearchNumber FlagCalendario
                    Else
                       SToSearch FlagCalendario
                    End If
               Case vbKeyF6
                    If FrameFinancas(0).Visible Then SToExclude
               Case vbKeyF7
                    If FrameFinancas(0).Visible Then SToSave
               Case vbKeyF8: SToNew
               Case vbKeyHome: If Shift = 4 Then SNextRegister FlagCalendario
               Case vbKeyEnd: If Shift = 4 Then SPreviousRegister FlagCalendario
               Case vbKeyPageUp: If Shift = 4 Then SFirstRegister FlagCalendario
               Case vbKeyPageDown: If Shift = 4 Then SLastRegister FlagCalendario
               Case vbKeyEscape: SToExit
               Case vbKeyControl
                    If FrameFinancas(3).Visible Then
                      Let AncoraObjeto = AncoraObjeto + 1
                      Select Case AncoraObjeto
                               Case 1: MonthViewContas.SetFocus
                               Case 2: ListViewHoje.SetFocus
                               Case 3: ListViewAmanha.SetFocus
                               Case Else
                                      AncoraObjeto = 1
                                      MonthViewContas.SetFocus
                      End Select
                   End If
        End Select
End Sub

Private Sub Form_Load()
     
        On Error GoTo errGoForm_Load
        
        S_Message "Iniciando Janela do Financeiro..."
                        S_CenterFormsSon HBSLoc, Me, 800
                        Me.Caption = "(Finanças) Contas a " & IIf(pFinanceiroOperation, "Receber", "Pagar")
                        S_BackColor Me
                        txtIDFinancas.BackColor = RGB(192, 223, 239)
                        Show
                        Me.Top = 0
                        If pFinanceiroOperation Then
                           lbl_Docmto(0).Caption = "Contrato"
                           lbl_Docmto(1).Caption = "Fatura"
                        End If
                         
                        S_Message "Verificar tabelas"
                                    If Not F_ResearchTables("Financeiro_Financas") Then GoTo GoForm_Load
                                    If Not F_ResearchTables("Cadastro_Clientes") Then GoTo GoForm_Load
                                    If Not F_ResearchTables("Cadastro_fornecedor") Then GoTo GoForm_Load
                        
                        S_Message "Carregando os lançamentos..."
                                    Let SqlViewContas = "Select * From Financeiro_Financas " & _
                                                        "Where (((Financeiro_Financas.FlagOperacao)=" & IIf(pFinanceiroOperation, "True", "False") & ") and ((Financeiro_Financas.FlagExclusao)=False) and ((Financeiro_Financas.FlagChequeCancelado)=False)) " & _
                                                        "Order by Financeiro_Financas.ID_Financas"
                                    Let SqlViewContasHoje = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, DataPrevisao, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao, Financeiro_Financas.Valor -  Financeiro_Financas.ValorParcial as Valor, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                                    " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ") " & _
                                                                    "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                                      " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                                      " and Financeiro_Financas.DataVencimento=#" & Format(Date, cMaskDateSql) & _
                                                                      "# and Financeiro_Financas.ValorPago=0" & _
                                                                      " and Financeiro_Financas.FlagExclusao=False " & _
                                                                      " and Financeiro_Financas.FlagChequeCancelado=False " & _
                                                                      " and Financeiro_Financas.FlagCancelado = False " & _
                                                                      " and Financeiro_Financas.ID_Banco <> 29 " & _
                                                                      " and Financeiro_Financas.ValorPago = 0 " & _
                                                                      "Order By Financeiro_Financas.DataVencimento"
                                    
                                    Let SqlViewContasAmanha = "Select Financeiro_Financas.ID_Financas, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.DataCadastro, DataPrevisao, Financeiro_Financas.FlagStatus, Vendas_Orcamentos.Situacao,  Financeiro_Financas.Valor, " & IIf(pFinanceiroOperation, "Cadastro_Clientes.Nome", "Cadastro_fornecedor.Nome") & " As Nome " & _
                                                              " FROM (Financeiro_Financas LEFT JOIN " & IIf(pFinanceiroOperation, "Cadastro_Clientes", "Cadastro_fornecedor") & " ON Financeiro_Financas.ID_Estabelecimento = " & IIf(pFinanceiroOperation, "Cadastro_Clientes.ID_Cliente", "Cadastro_fornecedor.ID_Fornecedor") & ") " & _
                                                              "  LEFT JOIN Vendas_Orcamentos ON Financeiro_Financas.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                                              " Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & " and Financeiro_Financas.DataVencimento=#" & Format(Date + 1, cMaskDateSql) & "# and Financeiro_Financas.FlagExclusao=False  and ((Financeiro_Financas.FlagChequeCancelado)=False) and Financeiro_Financas.FlagCancelado = False " & _
                                                              " and Financeiro_Financas.ID_Banco <> 29 " & _
                                                              " and Financeiro_Financas.ValorPago = 0 " & _
                                                              " Order By Financeiro_Financas.DataVencimento"
                                    Let SqlViewLancamentos = "Select * From Financeiro_Financas " & _
                                                             "Where Financeiro_Financas.FlagOperacao=" & IIf(pFinanceiroOperation, "True", "False") & " and Financeiro_Financas.DataCadastro=#" & Format(Date, cMaskDateSql) & "# and Financeiro_Financas.FlagExclusao=False and ((Financeiro_Financas.FlagChequeCancelado)=False) "

                        S_Message "Estabelecendo comunicação com o servidor.."
                                    Set rstContas = CreateObject("ADODB.RecordSet")
                                    Set rstContas.ActiveConnection = CnnConexao
                                        rstContas.Open SqlViewContas, , adOpenKeyset, adCmdTable
                                    
                                    Set rstContasHoje = CreateObject("ADODB.RecordSet")
                                    Set rstContasHoje.ActiveConnection = CnnConexao
                                        rstContasHoje.Open SqlViewContasHoje, , adOpenKeyset, adCmdTable
                                    
                                    Set rstContasAmanha = CreateObject("ADODB.RecordSet")
                                    Set rstContasAmanha.ActiveConnection = CnnConexao
                                        rstContasAmanha.Open SqlViewContasAmanha, , adOpenKeyset, adCmdTable
                                    
                                    Set rstLancamento = CreateObject("ADODB.RecordSet")
                                    Set rstLancamento.ActiveConnection = CnnConexao
                                       rstLancamento.Open SqlViewLancamentos, , adOpenKeyset, adCmdTable
                                        
                        SCombos
                        SListViewGrades
                        'SLancamentosDoDia Date, 4
                        SLancamentosDoDia IIf(actDataAtual.Text = vbNullString, Date, actDataAtual.Text), 4
                        Let FlagCalendario = True
                        Let DataAtual = Date
                        
                        S_Message "Configuração local..."
                                'Menu principal
                                mcroundbuttonMenu(23).ToolTipText = IIf(pFinanceiroOperation, "Recebidas", "Pagas")
                                mcroundbuttonMenu(24).ToolTipText = IIf(pFinanceiroOperation, "A Receber", "A Pagar")
                                
                                mcroundbuttonMenu(0).ToolTipText = "Navega para a primeira " & IIf(pFinanceiroOperation, "Receita.", "Despesa.")
                                mcroundbuttonMenu(26).ToolTipText = "Navega para a primeira " & IIf(pFinanceiroOperation, "Receita.", "Despesa.")
                                mcroundbuttonMenu(27).ToolTipText = "Navega para a " & IIf(pFinanceiroOperation, "Receita.", "Despesa.") & "anterior."
                                mcroundbuttonMenu(1).ToolTipText = "Navega para a " & IIf(pFinanceiroOperation, "Receita.", "Despesa.") & "anterior."
                                mcroundbuttonMenu(18).ToolTipText = "Navega para a próxima " & IIf(pFinanceiroOperation, "Receita.", "Despesa.")
                                mcroundbuttonMenu(2).ToolTipText = "Navega para a próxima " & IIf(pFinanceiroOperation, "Receita.", "Despesa.")
                                mcroundbuttonMenu(19).ToolTipText = "Navega para a última " & IIf(pFinanceiroOperation, "Receita.", "Despesa.")
                                mcroundbuttonMenu(3).ToolTipText = "Navega para a última " & IIf(pFinanceiroOperation, "Receita.", "Despesa.")
                                mcroundbuttonMenu(4).ToolTipText = "Relatórios das  " & IIf(pFinanceiroOperation, "Receitas.", "Despesas.")
                                mcroundbuttonMenu(17).ToolTipText = "Relatórios das  " & IIf(pFinanceiroOperation, "Receitas.", "Despesas.")
                                mcroundbuttonMenu(5).ToolTipText = "Pesquisar nas " & IIf(pFinanceiroOperation, "Receitas.", "Despesas.")
                                mcroundbuttonMenu(6).ToolTipText = "Excluir uma " & IIf(pFinanceiroOperation, "Receita.", "Despesa.")
                                mcroundbuttonMenu(7).ToolTipText = "Gravar e/ou Alterar uma " & IIf(pFinanceiroOperation, "Receita.", "Despesa.")
                                mcroundbuttonMenu(8).ToolTipText = "Registrar nova " & IIf(pFinanceiroOperation, "Receita.", "Despesa.")
                                mcroundbuttonMenu(25).ToolTipText = "Registrar nova " & IIf(pFinanceiroOperation, "Receita.", "Despesa.")
                                mcroundbuttonMenu(10).ToolTipText = "Sair do Finanças (" & IIf(pFinanceiroOperation, "Receitas", "Despesas") & ")"
                                mcroundbuttonMenu(28).ToolTipText = "Sair do Finanças (" & IIf(pFinanceiroOperation, "Receitas", "Despesas") & ")"
                                
                                'Controles
                                LabelStatus(0).Caption = IIf(pFinanceiroOperation, "A Receber", "A Pagar")
                                txtStatus.Caption = IIf(pFinanceiroOperation, "A RECEBER", "A PAGAR")
                                LabelStatus(1).Caption = IIf(pFinanceiroOperation, "A Receber", "A Pagar")
                                FrameFinancas(1).Caption = IIf(pFinanceiroOperation, "Receitas", "Despesas")
                                mcroundbuttonOperacao(0).ToolTipText = IIf(pFinanceiroOperation, "Cadastra Cliente", "Cadastro Fornecedor") & ".  Para cadastrar mais um utilize o cadastro normal, é mais rápido e prático."
                                OptionButtonFinancas(1).Caption = IIf(pFinanceiroOperation, "Recebidas", "Pagas")
                                OptionButtonFinancas(2).Caption = IIf(pFinanceiroOperation, "A Receber", "A Pagar")
                                LabelFinancas(10).Caption = IIf(pFinanceiroOperation, "Forma Pagto.", "Forma Pagto.")
                                'LabelFinancas(10).Caption = IIf(pFinanceiroOperation, "Deposito", "Cheque")
                                
                                'Inicar valores
                                Let lSave = False
                                Let AncoraObjeto = 1
                                actDataAtual.Text = Date
                                'actDataAtual.Text = !DataCadastro
                                S_ShotCutKeyBaseboard rstContas.AbsolutePosition, rstContas.RecordCount, Me

                       
                        'Carregar combo de Replicação.
                        Dim CountForParcelas As Integer
                        For CountForParcelas = 1 To IniFinancierAmount
                             ComboReplicar.AddItem F_Zero(CStr(CountForParcelas), 2)
                        Next
                        
                        'Montar o calendário.
                        With MonthViewContas
                               .Year = Year(Now)
                               .Month = Month(Now)
                               .Value = Date
                               .SetFocus
                        End With
                        
                        Dim CountFor As Integer
                        For CountFor = 1 To 60
                            ComboReplicar.AddItem F_Zero(CStr(CountFor), 2)
                        Next
                        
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
           rstContas.Close
           Set rstContas = Nothing
           rstContasHoje.Close
           Set rstContasHoje = Nothing
           rstContasAmanha.Close
           Set rstContasAmanha = Nothing
           rstLancamento.Close
           Set rstLancamento = Nothing
        
        S_EndOFMessage
End Sub

Private Sub ListViewHoje_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
          S_SortKeyListView ListViewHoje, ColumnHeader.Index - 1
End Sub

Private Sub ListViewHoje_DblClick()
          SListViewHojeEAmanha "Hoje"
End Sub

Private Sub ListViewHoje_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SListViewHojeEAmanha "Hoje"
End Sub

Private Sub ListViewAmanha_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
          S_SortKeyListView ListViewAmanha, ColumnHeader.Index - 1
End Sub

Private Sub ListViewAmanha_DblClick()
          SListViewHojeEAmanha "Amanha"
End Sub

Private Sub ListViewAmanha_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SListViewHojeEAmanha "Amanha"
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
               Case 0 'Primeiro Orçamento
                    SFirstRegister FlagCalendario
               Case 1 'Orçamento Anterior
                    SPreviousRegister FlagCalendario
               Case 2 'Proximo Orçamento
                    SNextRegister FlagCalendario
               Case 3 'Último Orçamento
                    SLastRegister FlagCalendario
               Case 4 'Relatorio
                    SToReport
               Case 5 'Pesquisar
                    SToSearch FlagCalendario
               Case 6 'Excluir
                    SToExclude
               Case 7 'Salvar
                    SToSave
               Case 8 'Novo
                    SToNew
               Case 10 'Sair
                    SToExit
               Case 11 'Recibo
                    If txtStatus.Caption <> "RECEBIDO" Then
                           S_ErroBox "Esse lançamento ainda não foi recebido.", _
                                     "Para gerar Recibo a Receita precisa estar com Status de Recebido...", _
                                     "Validação de Acesso..."
                           Exit Sub
                    End If
                    StoImprimirRecibo
               Case 12 'Voltar
                    FrameFinancas(0).Visible = False
                    FrameFinancas(3).Visible = True
               Case 13: SClonarLancamento
               Case 16 'Calendario
               Case 17 'Relatorio
                    SToReport
               Case 18 'Próximo dia no calendário
                    SNextRegister FlagCalendario
               Case 19 'Último Dia do calendário
                    SLastRegister FlagCalendario
               Case 13 'Email
               Case 21 'Pesquisa na principal
               Case 22 'Mostrar todas
                    LabelStatus(1).Caption = "em Aberto"
                    LabelHoje.Visible = False
                    LabelAmanha.Visible = False
                    ListViewAmanha.Visible = False
                    ListViewHoje.Height = 7000
                    LabelTotalAmanha.Visible = False
                    OptionButtonCalendario(0).Visible = False
                    OptionButtonCalendario(1).Visible = False
                    SGrades MonthViewContas.Value, 3, OptionButtonCalendario(0).Value
               Case 23 'Mostrar as recebidas
                    LabelStatus(1).Caption = IIf(pFinanceiroOperation, "Recebidas", "Pagas")
                    LabelHoje.Visible = True
                    LabelAmanha.Visible = True
                    ListViewAmanha.Visible = True
                    ListViewHoje.Height = 2000
                    LabelTotalAmanha.Visible = True
                    'OptionButtonCalendario(0).Visible = True
                    'OptionButtonCalendario(1).Visible = True
                    SGrades MonthViewContas.Value, 1, OptionButtonCalendario(0).Value
               Case 24 'Mostrar a receber
                    LabelStatus(1).Caption = IIf(pFinanceiroOperation, "A Receber", "A Pagar")
                    LabelHoje.Visible = True
                    LabelAmanha.Visible = True
                    ListViewAmanha.Visible = True
                    ListViewHoje.Height = 2000
                    LabelTotalAmanha.Visible = True
                    'OptionButtonCalendario(0).Visible = True
                    'OptionButtonCalendario(1).Visible = True
                    SGrades MonthViewContas.Value, 2, OptionButtonCalendario(0).Value
               Case 25 'Lancamento
                    
                    FrameFinancas(3).Visible = False
                    FrameFinancas(0).Visible = True
                    SToNew
               Case 26 'Primeiro dia do calendário
                    SFirstRegister FlagCalendario
               Case 27 'Dia Anterior do calendário
                    SPreviousRegister FlagCalendario
               Case 28 'Sair
                    SToExit
        End Select
End Sub

Private Sub mcroundbuttonOperacao_Click(Index As Integer)
        Dim NewDateNow As Date
        
        Select Case Index
               Case 0: SToCadastro
               Case 1
                    If txtValor.Text = "" Then
                       S_ErroBox "Não existe Valor informado.", _
                                 "Informe um Valor para o lançamento.", _
                                 "Validação de campos"
                       txtValor.SetFocus
                    Else
                       STituloGradeReplicar
                    End If
               Case 2
                    Let pFlagParcelamento = True
                    
                    If txtValor.Text = "" Or txtValor.Text = "0" Then
                       S_ErroBox "Não existe Valor informado.", _
                                 "Informe um Valor para o lançamento.", _
                                 "Validação de campos"
                       txtValor.SetFocus
                    Else
                        If txtIDFinancas.Text = vbNullString Then SToSave
                        'FinanceiroFinanceiro.Enabled = False
'                        With FinanceiroFinanceiroParcelas
'                               .PassVarID = IIf(txtIDFinancas.Text = vbNullString, txtIDFinancas.Tag, txtIDFinancas.Text)
'                               .PassVarValor = TxtValor.Text
'                               .PassContaID = comBancos.ID
'                               .Show
'                        End With

                        FrameLancamentoParcial.Visible = True: FrameLancamentoParcial.Top = 120
                        Let SqlView = "Select * From Financeiro_FinancasParcelamento " & _
                                              "Where ((Financeiro_FinancasParcelamento.FlagExclusao)=False)"
                               
                        SOpenTable "Financeiro_FinancasParcelamento", SqlView, False
                        Set rstParcelamento = CreateObject("ADODB.RecordSet")
                        Set rstParcelamento.ActiveConnection = CnnConexao
                            rstParcelamento.Open SqlView, CnnConexao, adOpenKeyset, adCmdTable
                        
                            
                        txtValorTotal.Text = Format(txtValor, cMaskCurrency)
                        STituloGrade
                        SLoadForGrade
                        With MSHFlexGridParcelamento
                               .TextMatrix(1, 0) = txtIDFinancas
                               .Row = 1: .Col = 2
                               'Posicionando combo
                               ComboFormaDePagamento.Visible = True
                               ComboFormaDePagamento.Top = .Top + (.CellTop - 10)
                               ComboFormaDePagamento.Left = .Left + (.CellLeft - 30)
                               ComboFormaDePagamento.Height = (.CellHeight + 10)
                               ComboFormaDePagamento.Width = .CellWidth
                               ComboFormaDePagamento.SetFocus
                        End With
                       MSHFlexGridParcelamento.Col = 1
                        MSHFlexGridParcelamento.Row = 1
                        MSHFlexGridParcelamento.SetFocus
                    End If
               Case 3
                    FrameFinancas(7).Visible = False
                    FrameFinancas(5).Visible = False
                    FrameFinancas(2).Visible = True
               Case 4
                    FrameFinancas(1).Enabled = True
                    FrameFinancas(2).Enabled = True
                    comEstabelecimento.SetFocus
               Case 6 'Replicação
                    If Trim(ComboReplicar.Text) = vbNullString Then
                       S_ErroBox "Não poderá replicar sem a quantidade de vezes", _
                                 "Informe quantas vezes deseja replicar o lançamento.", _
                                 "Validação de Campos."
                       GoTo GoCommandFinancas
                    End If
                    If Trim(actVencimento.Text) = vbNullString Then
                       S_ErroBox "Não pode replicar sem a data de vencimento", _
                                 "Informe uma data de vencimento válida.", _
                                 "Validação de Campos."
                       GoTo GoCommandFinancas
                    End If
                    If Trim(txtValor.Text) = vbNullString Then
                       S_ErroBox "Não pode replicar sem o Valor", _
                                 "Informe um Valor válido.", _
                                 "Validação de Campos."
                       GoTo GoCommandFinancas
                    End If
                    
                    STituloGradeReplicar
                    Dim CountForReplicar As Integer
                    Dim Vez1 As Boolean
                    Vez1 = True
                    With MSHFlexGridReplicar
                           Let NewDateNow = actVencimento.Text
                           For CountForReplicar = 1 To ComboReplicar.Text
                                .TextMatrix(.Rows - 1, 0) = F_Zero(CStr(CountForReplicar), 5)
                                If Vez1 Then
                                    .TextMatrix(.Rows - 1, 1) = actVencimento.Text
                                    Vez1 = False
                                Else
                                  If OptVencimento(0).Value Then
                                       .TextMatrix(.Rows - 1, 1) = F_NewMonth(NewDateNow)  'IIf(CountForReplicar = 1, NewDateNow, F_NewMonth(NewDateNow))
                                  Else
                                       .TextMatrix(.Rows - 1, 1) = CDate(NewDateNow + 30)
                                  End If
                                End If
                                .TextMatrix(.Rows - 1, 2) = F_Week(F_NewMonth(NewDateNow), True)
                                .TextMatrix(.Rows - 1, 3) = Format(txtValor.Text, cMaskCurrency)
                                Let NewDateNow = .TextMatrix(.Rows - 1, 1)
                                
                                .AddItem vbNullString
                           Next
                    End With
                    S_FlexColor RGB(223, 220, 220), RGB(255, 255, 255), MSHFlexGridReplicar
                    mcroundbuttonMenu(7).Visible = True
                    mcroundbuttonMenu(8).Visible = True
                    
                    With MSHFlexGridReplicar
                           .Row = 1: .Col = 0: .SetFocus
                    End With
                    Let FlagReplicarON = True
               Case 7
                    SToSave
               Case 8
                    FlagReplicarON = False
                    STituloGradeReplicar
                    FrameFinancas(5).Visible = False
                    FrameFinancas(7).Visible = False
                    FrameFinancas(2).Visible = True
        End Select
        
GoCommandFinancas:
              S_EndOFMessage
End Sub

Private Sub MonthViewContas_DateClick(ByVal DateClicked As Date)
          Let DataAtual = DateClicked
          SGrades DateClicked, 2, OptionButtonCalendario(0).Value
End Sub

Private Sub MonthViewContas_GetDayBold(ByVal StartDate As Date, ByVal Count As Integer, State() As Boolean)
On Error Resume Next
          Dim rstMarcarData As New ADODB.Recordset
          Dim SqlViewMarcarData As String
          
          S_Message "Marcar as data que tenham Lançamentos"
                    Let SqlViewMarcarData = "SELECT DISTINCT Financeiro_Financas.DataVencimento From Financeiro_Financas " & _
                                                       "WHERE (((Financeiro_Financas.FlagExclusao)=False) " & _
                                                       "AND ((Financeiro_Financas.FlagOperacao)=" & IIf(pFinanceiroOperation, "True", "False") & _
                                                       ") AND ((Financeiro_Financas.ValorPago)=0))"
                    rstMarcarData.Open SqlViewMarcarData, CnnConexao, adOpenKeyset, adCmdTable
                    With rstMarcarData
                           If .RecordCount = 0 Then GoTo GoMontViewContas
                           Do While Not .EOF
                                    On Error Resume Next
                                    If (!DataVencimento - StartDate) >= 1 Then
                                       State(!DataVencimento - StartDate) = True
                                    End If
                                    'on error GoTo 0
                                    
                                    .MoveNext
                           Loop
                           .Close
                    End With
                    Set rstMarcarData = Nothing
                         
GoMontViewContas:
               S_EndOFMessage
End Sub

Private Sub MonthViewContas_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             With MonthViewContas
                    Let DataAtual = .Value
                    SLancamentosDoDia .Value, 4
                    SGrades .Value, 2, OptionButtonCalendario(0).Value
             End With
          End If
End Sub

Private Sub MSHFlexGridParcelamento_KeyPress(KeyAscii As Integer)
            On Error GoTo errMshfDetalhesKeyPress

            With MSHFlexGridParcelamento
                   Select Case KeyAscii
                            Case vbKeyReturn
                                   Select Case .Col
                                             Case 3
                                                     If Len(.Text) > 6 Then
                                                        S_ErroBox "Tamanho ultrapassado", _
                                                                      "Informe no número do cheque com até 6 posições.", _
                                                                      "Validação na Grade..."
                                                        .Col = 3: .SetFocus
                                                     Else
                                                        .Col = 4: .SetFocus
                                                     End If
                                             Case 4 'Valor
                                                     If Trim(.Text) = vbNullString Then
                                                        CommandParcelamento(0).SetFocus
                                                     Else
                                                         If CDbl(.Text) > CDbl(txtValorTotal.Text) Then
                                                            S_ErroBox "O Valor informado é superior ao Valor Total do documento.", _
                                                                          "Informe um valor menor ou igual ao do documento.", _
                                                                          "Validação de Valores"
                                                            .Col = 4: .SetFocus
                                                         Else
                                                            .Text = Format(.Text, cMaskCurrency)
                                                            .Col = 5
                                                            
                                                            ActiveDateParcelamento.Visible = True
                                                            ActiveDateParcelamento.Top = .Top + (.CellTop - 10)
                                                            ActiveDateParcelamento.Left = .Left + (.CellLeft - 30)
                                                            ActiveDateParcelamento.Height = (.CellHeight + 10)
                                                            ActiveDateParcelamento.Width = .CellWidth
                                                            ActiveDateParcelamento.SetFocus
                                                         End If
                                                     End If
                                            Case 5 'Data
                                                   If Trim(.Text) = vbNullString Then
                                                         S_ErroBox "A Data ficou branca (Vazia).", _
                                                                       "Informe uma Data válida.", _
                                                                       "Validação de Campos."
                                                         ActiveDateParcelamento.Visible = True
                                                         ActiveDateParcelamento.SetFocus
                                                   Else
                                                        .Col = 6
                                                   End If
                                            Case 6 'Observacao
                                                    .AddItem vbNullString
                                                    
                                                    SCalculoTotalNaGrade
                                                    SLastLine MSHFlexGridParcelamento
                                                    S_FlexColor RGB(223, 220, 220), RGB(255, 255, 255), MSHFlexGridParcelamento
                                                    
                                                    ActiveDateParcelamento.Visible = False
                                                    CommandParcelamento(0).Enabled = True
                                                    
                                                    .Row = .Rows - 1
                                                    .Col = 2

                                                    ComboFormaDePagamento.Visible = True
                                                    ComboFormaDePagamento.Top = .Top + (.CellTop - 10)
                                                    ComboFormaDePagamento.Left = .Left + (.CellLeft - 30)
                                                    ComboFormaDePagamento.Height = (.CellHeight + 10)
                                                    ComboFormaDePagamento.Width = .CellWidth
                                                    ComboFormaDePagamento.SetFocus
                                   End Select
                           Case vbKeyBack
                                   If .Col >= 2 And .Col <= 5 Then
                                      If Trim(.Text) <> vbNullString Then
                                         .Text = Left(.Text, Len(.Text) - 1)
                                        End If
                                   End If
                           Case 44
                                  If .Col = 4 Then .Text = .Text + Chr(KeyAscii)
                           Case Else
                                  If .Col >= 2 And .Col <= 5 Then
                                     If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                                  Else
                                     .Text = .Text + Chr(KeyAscii)
                                  End If
                 End Select
            End With

            Exit Sub

errMshfDetalhesKeyPress:
            S_ErroBox "Erro de digitação.", _
                          "Houve algum erro em alguma celula.  Verifique.", _
                          "Validação de Digitação."
            Exit Sub

End Sub

Private Sub MSHFlexGridParcelamento_SelChange()
          With MSHFlexGridParcelamento
                 Select Case .Col
                          Case 2
                                 ComboFormaDePagamento.id = IIf(.TextMatrix(.Row, 1) = vbNullString, 0, .TextMatrix(.Row, 1))
                                 ComboFormaDePagamento.Visible = True
                                 ComboFormaDePagamento.Top = .Top + (.CellTop - 10)
                                 ComboFormaDePagamento.Left = .Left + (.CellLeft - 30)
                                 ComboFormaDePagamento.Height = (.CellHeight + 10)
                                 ComboFormaDePagamento.Width = .CellWidth
                                 ComboFormaDePagamento.SetFocus
                          Case 4
                                 CommandParcelamento(0).Enabled = Not Trim(.TextMatrix(.Row, 4)) = vbNullString
                          Case 5
                                 ActiveDateParcelamento.Text = IIf(.TextMatrix(.Row, 5) = vbNullString, vbNullString, .TextMatrix(.Row, 5))
                                 ActiveDateParcelamento.Visible = True
                                 ActiveDateParcelamento.Top = .Top + (.CellTop - 10)
                                 ActiveDateParcelamento.Left = .Left + (.CellLeft - 30)
                                 ActiveDateParcelamento.Height = (.CellHeight + 10)
                                 ActiveDateParcelamento.Width = .CellWidth
                                 ActiveDateParcelamento.SetFocus
                          Case Else
                                 ComboFormaDePagamento.Visible = False
                                 ActiveDateParcelamento.Visible = False
                 End Select
                 
                 S_ToMarkRowsActive .Row, MSHFlexGridParcelamento
                 .Col = 0
          End With
End Sub
Private Sub MSHFlexGridPelaPrevisao_DblClick()
          With MSHFlexGridPelaPrevisao
                 SMSHFlexGridFinancas .TextMatrix(.Row, 0)
          End With
End Sub

Private Sub MSHFlexGridPelaPrevisao_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             With MSHFlexGridPelaPrevisao
                    SMSHFlexGridFinancas .TextMatrix(.Row, 0)
             End With
          End If
End Sub

Private Sub MSHFlexGridPelaPrevisao_SelChange()
           S_ToMarkRowsActive MSHFlexGridPelaPrevisao.Row, MSHFlexGridPelaPrevisao
           MSHFlexGridPeloVencimento.Col = 0
End Sub

Private Sub MSHFlexGridPeloVencimento_DblClick()
        On Error GoTo ErroMSHFlexGrid
        
        With MSHFlexGridPeloVencimento
             SMSHFlexGridFinancas .TextMatrix(.Row, 0)
        End With
        
ErroMSHFlexGrid:
        S_EndOFMessage
End Sub

Private Sub MSHFlexGridPeloVencimento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           With MSHFlexGridPeloVencimento
                If .TextMatrix(.Row, 0) <> vbNullString Then
                   SMSHFlexGridFinancas .TextMatrix(.Row, 0)
                End If
           End With
        End If
End Sub

Private Sub MSHFlexGridPeloVencimento_SelChange()
        S_ToMarkRowsActive MSHFlexGridPeloVencimento.Row, MSHFlexGridPeloVencimento
        MSHFlexGridPeloVencimento.Col = 0
End Sub

Private Sub MSHFlexGridLancamentosParciais_SelChange()
        S_ToMarkRowsActive MSHFlexGridLancamentosParciais.Row, MSHFlexGridLancamentosParciais
        MSHFlexGridLancamentosParciais.Col = 0
End Sub

Private Sub MSHFlexGridReplicar_Click()
     S_ToMarkActiveCell MSHFlexGridReplicar.Col, MSHFlexGridReplicar.Row, MSHFlexGridReplicar
End Sub

Private Sub MSHFlexGridReplicar_KeyPress(KeyAscii As Integer)
        'If KeyAscii = vbKeyReturn Then CommandFinancas(6).SetFocus
                On Error GoTo errMshfDetalhesKeyPress
        
                    With MSHFlexGridReplicar
                         Select Case KeyAscii
                                Case vbKeyUp
                                     S_ToMarkActiveCell .Col, .Row, MSHFlexGridReplicar
                                Case vbKeyReturn
                                     Select Case .Col
                                            Case 1 'Data
                                                 Dim Axdata As String
                                                 Axdata = CDate(.Text)
                                                 If IsDate(.Text) Then
                                                        If Trim(.Text) = vbNullString Then
                                                           S_ErroBox "Data informada é invalida.", _
                                                                     "Informe uma Data valida da Parcela.", _
                                                                     "Validação de dados."
                                                           .Col = 1
                                                           .SetFocus
                                                           Exit Sub
                                                        Else
                                                           .TextMatrix(.Row, 2) = F_Week(.TextMatrix(.Row, 1), True)
                                                           
                                                           .Col = 3
                                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridReplicar
                                                           .SetFocus
                                                        End If
                                                 End If
                                            Case 3 'Valor
                                                 If .Text = vbNullString Then .Text = 0
                                                 .Text = Format(.Text, cMaskCurrency)
                                                 If .TextMatrix(.Row, 3) = 0 Then
                                                    S_ErroBox "Valor da Parcela não pode ser zero.", _
                                                              "Informe o valor da Parcela.", _
                                                              "Validação de dados."
                                                    .Col = 3
                                                    .SetFocus
                                                    Exit Sub
                                                 Else
                                                    .Col = 1
                                                 End If
                                                 S_ToMarkActiveCell .Col, .Row, MSHFlexGridReplicar
                                                 SLastLine MSHFlexGridReplicar
                                          End Select
                                     Case vbKeyBack
                                          If .Col = 1 Or .Col = 3 Then
                                             If Trim(.Text) <> vbNullString Then
                                                S_ToMarkActiveCell .Col, .Row, MSHFlexGridReplicar
                                                .Text = vbNullString
                                             End If
                                          End If
                                          If .Col = 1 Or .Col = 3 Then
                                             If Trim(.Text) <> vbNullString Then
                                                S_ToMarkActiveCell .Col, .Row, MSHFlexGridReplicar
                                               .Text = Left(.Text, Len(.Text) - 1)
                                             End If
                                          End If
                                      Case 44
                                           If .Col = 1 Or .Col = 3 Then .Text = .Text + Chr(KeyAscii)
                                      Case 48 To 57
                                            If .Col = 1 Or .Col = 3 Then .Text = .Text + Chr(KeyAscii)
                                            If Val(.TextMatrix(.Row, 1)) > 31 Then .Text = vbNullString
                                            If .Col = 1 Then
                                                If Len(.Text) = 2 Then .TextMatrix(.Row, 1) = .TextMatrix(.Row, 1) & "/"
                                                If Len(.Text) = 5 Then .TextMatrix(.Row, 1) = .TextMatrix(.Row, 1) & "/"
                                            End If

                                      Case Else
                                           If .Col = 1 Or .Col = 3 Then
                                              .Text = .Text + Chr(KeyAscii)
                                              
                                           ElseIf .Col = 3 Then
                                                  If KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
                                                  
                                                  Else
                                                     .Text = .Text + Chr(KeyAscii)
                                                  End If
                                           End If
                               End Select
                        End With
                        Exit Sub
                        
GoMSHFDetalhes:
               MSHFlexGridReplicar.Col = 2: MSHFlexGridReplicar.Row = 1
               S_ToMarkActiveCell MSHFlexGridReplicar.Col, MSHFlexGridReplicar.Row, MSHFlexGridReplicar
               MSHFlexGridReplicar.SetFocus

               S_EndOFMessage
               Exit Sub

errMshfDetalhesKeyPress:
            S_ErroBox "Erro de digitação. Data ou valor informado errado", _
                      "Houve um erro em alguma celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub

End Sub

Private Sub MSHFlexGridReplicar_SelChange()
        'S_ToMarkRowsActive MSHFlexGridReplicar.Row, MSHFlexGridReplicar
        'MSHFlexGridReplicar.Col = 1
End Sub

Private Sub OptionButtonCalendario_Click(Index As Integer)
           OptionButtonCalendario(0).FontBold = False
           OptionButtonCalendario(1).FontBold = False
           
           OptionButtonCalendario(Index).FontBold = True
End Sub

Private Sub OptionButtonFinancas_Click(Index As Integer)
           Dim CountOption As Integer
           
           For CountOption = 0 To OptionButtonFinancas.Count - 1
                OptionButtonFinancas(CountOption).FontBold = False
           Next
           OptionButtonFinancas(Index).FontBold = True
           
           Select Case Index
                    Case 4: actDataAtual.Visible = True
                    Case Else
                           actDataAtual.Visible = False
           End Select
           
           FrameFinancas(1).Enabled = True
           FrameFinancas(2).Enabled = True
           SToNew
           SLancamentosDoDia Date, Index
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyNew": SToNew
               Case "keyTodas"
                       LabelStatus(1).Caption = "Todas"
                       LabelHoje.Visible = False
                       LabelAmanha.Visible = False
                       ListViewAmanha.Visible = False
                       ListViewHoje.Height = 4000
                       LabelTotalAmanha.Visible = False
                       OptionButtonCalendario(0).Visible = False
                       OptionButtonCalendario(1).Visible = False
                       SGrades MonthViewContas.Value, 0, OptionButtonCalendario(0).Value
               Case "keyRecebidasPagas"
                       LabelStatus(1).Caption = IIf(pFinanceiroOperation, "Recebidas", "Pagas")
                       LabelHoje.Visible = True
                       LabelAmanha.Visible = True
                       ListViewAmanha.Visible = True
                       ListViewHoje.Height = 2000
                       LabelTotalAmanha.Visible = True
                       'OptionButtonCalendario(0).Visible = True
                       'OptionButtonCalendario(1).Visible = True
                       SGrades MonthViewContas.Value, 1, OptionButtonCalendario(0).Value
               Case "keyAReceberAPagar"
                       LabelStatus(1).Caption = IIf(pFinanceiroOperation, "A Receber", "A Pagar")
                       LabelHoje.Visible = True
                       LabelAmanha.Visible = True
                       ListViewAmanha.Visible = True
                       ListViewHoje.Height = 2000
                       LabelTotalAmanha.Visible = True
                       'OptionButtonCalendario(0).Visible = True
                       'OptionButtonCalendario(1).Visible = True
                       SGrades MonthViewContas.Value, 2, OptionButtonCalendario(0).Value
               Case "keyEmAberto"
                       LabelStatus(1).Caption = "em Aberto"
                       LabelHoje.Visible = False
                       LabelAmanha.Visible = False
                       ListViewAmanha.Visible = False
                       ListViewHoje.Height = 4000
                       LabelTotalAmanha.Visible = False
                       OptionButtonCalendario(0).Visible = False
                       OptionButtonCalendario(1).Visible = False
                       SGrades MonthViewContas.Value, 3, OptionButtonCalendario(0).Value
               Case "keyGrid"
                       Let FlagCalendario = True
                       SGrades Date, 2, OptionButtonCalendario(0).Value
               Case "keySave": SToSave
               Case "keyExclude": SToExclude
               Case "keySearch": SToSearch FlagCalendario
               Case "keyReport": SToReport
               Case "keyLast": SLastRegister FlagCalendario
               Case "keyNext": SNextRegister FlagCalendario
               Case "keyPrevious": SPreviousRegister FlagCalendario
               Case "keyFirst": SFirstRegister FlagCalendario
        End Select
End Sub


Private Sub txtAutomaticoParcial_Change()
          STotalLancamento
          rstContas.Close
          Set rstContas = CreateObject("ADODB.RecordSet")
          Set rstContas.ActiveConnection = CnnConexao
              rstContas.Open SqlViewContas, , adOpenKeyset, adCmdTable
              
          'SToLoad
          
End Sub

Private Sub txtDocumento_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtDocumento_GotFocus()
        With txtDocumento
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDocumento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFinancas("Documento") Then
              If TxtNotaFiscal.Text = "" Then TxtNotaFiscal.Text = txtDocumento.Text
              TxtNotaFiscal.SetFocus
           End If
        Else
            If FChecaFatura Then KeyAscii = 0
        End If
End Sub

Private Sub txtDocumento_LostFocus()
        txtDocumento.BackColor = IniColorLostFocus
End Sub


Private Sub txtIDFinancas_Change()
        'mcroundbuttonOperacao(1).Enabled = Trim(txtIDFinancas.Text) = vbNullString
End Sub

Private Sub txtAutomaticoGrade_Change()
        On Error Resume Next
        With txtAutomaticoGrade
               If Trim(.Text) = vbNullString Then Exit Sub
               With rstContas
                  If .RecordCount > 0 Then .MoveLast: .MoveFirst
                  .Find "ID_Financas=" & txtAutomaticoGrade.Text
                  If Not .EOF Then SToLoad
               End With
        End With
End Sub


Private Sub txtNotaFiscal_GotFocus()
        With TxtNotaFiscal
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNotaFiscal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comSubGrupo.SetFocus
         
'        If KeyAscii = vbKeyReturn Then
'           If FFinancas("NotaFiscal") Then comSubGrupo.SetFocus
'        Else
'           If FChecaFatura Then KeyAscii = 0
'        End If
End Sub

Private Sub txtNotaFiscal_LostFocus()
        TxtNotaFiscal.BackColor = IniColorLostFocus
End Sub

Private Sub txtObjeto_Change()
       lSave = False: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtObjeto_GotFocus()
        With txtObjeto
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObjeto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValor.SetFocus
End Sub

Private Sub txtObjeto_LostFocus()
        txtObjeto.BackColor = IniColorLostFocus
End Sub

Private Sub txtRefazerParcelamento_Change()
        If Trim(txtRefazerParcelamento.Text) <> vbNullString Then
           With rstLancamento
                If .RecordCount > 0 Then .MoveFirst
                .Find "ID_Financas=" & txtRefazerParcelamento.Text
                If Not .EOF Then SToLoad
           End With
        End If
        S_EndOFMessage
End Sub

Private Sub txtValor_GotFocus()
        With txtValor
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFinancas("Valor") Then
              actPagamento.SetFocus
           
           ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
           End If
        End If
End Sub

Private Sub txtValor_LostFocus()
        If txtValor.Text = vbNullString Then txtValor.Text = 0
        txtValor.BackColor = IniColorLostFocus
        STotalLancamento
End Sub

Private Sub txtValorPago_Change()
       lSave = False: S_Buttom "IO", lSave, Me
       If Not IsNumeric(txtValorPago.Text) Then txtValorPago.Text = 0
End Sub

Private Sub txtValorPago_GotFocus()
        With txtValorPago
               .SelLength = .MaxLength
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorPago_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFinancas("ValorPago") Then
              SToSave
           End If
        End If
End Sub

Private Sub txtValorPago_LostFocus()
        txtValorPago.BackColor = IniColorLostFocus
End Sub


Private Function FChecaFatura() As Boolean
        If txtPedido.Text <> vbNullString Then
               S_ErroBox "Lançamento gerado por Fatura.", _
                         "Este campo não pode ser alterado", _
                         "Validação de banco de dados."
               FChecaFatura = True
        Else
               FChecaFatura = False
       End If
End Function


Rem *** TO DIVIDE IN LINE THE VALUES *****************************
Public Sub S_ToDivideInLine(aString As String, aSizeString As Integer)
       Dim SizeString As Integer
       Dim OneLine As String
       If IniCheckComplement = "" Then IniCheckComplement = "*"
       If Trim(aString) = vbNullString Then Exit Sub
       If aSizeString = 0 Then Exit Sub
       
       Let pExtensiveLineOne = vbNullString
    
          Let pExtensiveLineTwo = vbNullString
       
       If Len(aString) > aSizeString Then
          Let OneLine = Left$(aString, aSizeString)
          Let pExtensiveLineOne = Left$(Left$(OneLine, InStrRev(OneLine, " ", True)) & String$(aSizeString, IniCheckComplement), aSizeString)
          Let pExtensiveLineTwo = Left$(Mid$(aString, InStrRev(Left$(aString, aSizeString), " ", True), Len(aString)) & String$(aSizeString, IniCheckComplement), aSizeString)
       Else
          Let pExtensiveLineOne = Left$(aString & String$(aSizeString, IniCheckComplement), aSizeString)
          Let pExtensiveLineTwo = String$(aSizeString, IniCheckComplement)
       End If
End Sub

Rem *** TRANSPORMA A DATA EM DATA EXTENDIDA **********************************************
Public Function F_DateExtense(data As Date)
       Dim FormatData As String
       Let FormatData = Format(data, "Long Date")
       F_DateExtense = "São Paulo, " + Right(FormatData, Len(FormatData) - InStr(FormatData, ","))
End Function
Rem **************************************************************************************

Rem *** RETORNA O MES POR EXTENSO **********************************************
Public Function F_ExtractsMonth(argData As Date) As String
       F_ExtractsMonth = Choose(Month(argData), "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro")
End Function
Rem ******************************************************************************

