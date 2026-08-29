VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Begin VB.Form FinanceiroContas 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Finanças) Detalhe do orçamento..."
   ClientHeight    =   6750
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12030
   Icon            =   "Financeiro_Contas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6750
   ScaleWidth      =   12030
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
      Left            =   600
      MaxLength       =   12
      TabIndex        =   51
      ToolTipText     =   "Valor da Receita"
      Top             =   600
      Visible         =   0   'False
      Width           =   1740
   End
   Begin VB.Frame FrameFinancas 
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
      ForeColor       =   &H80000001&
      Height          =   5420
      Index           =   0
      Left            =   1665
      TabIndex        =   8
      Top             =   940
      Visible         =   0   'False
      Width           =   8595
      Begin VB.Frame FrameFinancas 
         Height          =   1695
         Index           =   4
         Left            =   -6840
         TabIndex        =   47
         Top             =   1440
         Visible         =   0   'False
         Width           =   8355
         Begin MSComctlLib.ListView ListViewLancamento 
            Height          =   1455
            Left            =   75
            TabIndex        =   48
            Top             =   165
            Width           =   8175
            _ExtentX        =   14420
            _ExtentY        =   2566
            View            =   3
            LabelEdit       =   1
            Sorted          =   -1  'True
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   14737632
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   0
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
         ForeColor       =   &H80000001&
         Height          =   3495
         Index           =   1
         Left            =   2160
         TabIndex        =   24
         Top             =   120
         Width           =   8355
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Left            =   6240
            Picture         =   "Financeiro_Contas.frx":628A
            Style           =   1  'Graphical
            TabIndex        =   44
            Top             =   1260
            Width           =   375
         End
         Begin VB.TextBox txtIDFinancas 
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
            Left            =   1680
            MaxLength       =   12
            TabIndex        =   42
            ToolTipText     =   "Valor da Receita"
            Top             =   360
            Width           =   1740
         End
         Begin VB.TextBox txtDocumento 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1680
            MaxLength       =   50
            TabIndex        =   28
            ToolTipText     =   "Documento da Despesa"
            Top             =   1260
            Width           =   4575
         End
         Begin VB.TextBox txtValor 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   6360
            MaxLength       =   12
            TabIndex        =   27
            ToolTipText     =   "Valor da Receita"
            Top             =   2160
            Width           =   1740
         End
         Begin VB.ComboBox comTipo 
            Height          =   315
            Left            =   7320
            TabIndex        =   25
            Top             =   1260
            Width           =   870
         End
         Begin SimpleCombo.Combo comEstabelecimento 
            Height          =   315
            Left            =   1680
            TabIndex        =   26
            Top             =   840
            Width           =   6495
            _ExtentX        =   11456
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
         Begin rdActiveDate.ActiveDate actRegistro 
            Height          =   315
            Left            =   1680
            TabIndex        =   29
            Top             =   2160
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            BackColor       =   16777215
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BackColor       =   16777215
            FontBold        =   -1  'True
            FontName        =   "MS Sans Serif"
            FontSize        =   8,25
         End
         Begin rdActiveDate.ActiveDate actVencimento 
            Height          =   315
            Left            =   1680
            TabIndex        =   30
            Top             =   3020
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            BackColor       =   16777215
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BackColor       =   16777215
            FontBold        =   -1  'True
            FontName        =   "MS Sans Serif"
            FontSize        =   8,25
         End
         Begin SimpleCombo.Combo comSubGrupo 
            Height          =   315
            Left            =   1680
            TabIndex        =   31
            Top             =   1680
            Width           =   6495
            _ExtentX        =   11456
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
         Begin rdActiveDate.ActiveDate actPrevisao 
            Height          =   315
            Left            =   1680
            TabIndex        =   45
            Top             =   2580
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            BackColor       =   16777215
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BackColor       =   16777215
            FontBold        =   -1  'True
            FontName        =   "MS Sans Serif"
            FontSize        =   8,25
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Previsão:"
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
            Index           =   6
            Left            =   750
            TabIndex        =   46
            Top             =   2580
            Width           =   855
         End
         Begin MSForms.CommandButton CommandButtonOpcoes 
            Height          =   615
            Left            =   5040
            TabIndex        =   41
            ToolTipText     =   "Chamar a janela de pesquisa de consulta de produtos"
            Top             =   2760
            Width           =   3135
            VariousPropertyBits=   25
            Caption         =   " Pagar"
            PicturePosition =   327683
            Size            =   "5530;1085"
            FontEffects     =   1073750016
            FontHeight      =   195
            FontCharSet     =   0
            FontPitchAndFamily=   2
            ParagraphAlign  =   3
         End
         Begin VB.Label lbl_Doc 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo:"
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
            Left            =   6750
            TabIndex        =   39
            Top             =   1260
            Width           =   465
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   1
            Left            =   270
            TabIndex        =   38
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   0
            Left            =   45
            TabIndex        =   37
            Top             =   840
            Width           =   1560
         End
         Begin VB.Label lbl_Docmto 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Documento:"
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
            Left            =   525
            TabIndex        =   36
            Top             =   1260
            Width           =   1080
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   2
            Left            =   585
            TabIndex        =   35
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   3
            Left            =   795
            TabIndex        =   34
            Top             =   2160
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   4
            Left            =   495
            TabIndex        =   33
            Top             =   3015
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   5
            Left            =   5385
            TabIndex        =   32
            Top             =   2160
            Width           =   825
         End
         Begin VB.Image ImageIcones 
            Height          =   480
            Index           =   1
            Left            =   7680
            Picture         =   "Financeiro_Contas.frx":6374
            ToolTipText     =   "Documento Paga/Recido"
            Top             =   240
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image ImageIcones 
            Height          =   480
            Index           =   2
            Left            =   7680
            Picture         =   "Financeiro_Contas.frx":667E
            ToolTipText     =   "Documento A Pagar/A Receber"
            Top             =   240
            Visible         =   0   'False
            Width           =   480
         End
      End
      Begin VB.Frame FrameFinancas 
         Height          =   1695
         Index           =   2
         Left            =   120
         TabIndex        =   11
         Top             =   3600
         Visible         =   0   'False
         Width           =   8355
         Begin VB.TextBox txtCheque 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2040
            MaxLength       =   6
            TabIndex        =   16
            ToolTipText     =   "Código do Depósito da Receita"
            Top             =   1200
            Width           =   1635
         End
         Begin VB.TextBox txtObjeto 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   4800
            MaxLength       =   50
            TabIndex        =   15
            ToolTipText     =   "Objeto da Receita"
            Top             =   1215
            Width           =   3375
         End
         Begin VB.TextBox txtValorPago 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   4815
            MaxLength       =   12
            TabIndex        =   14
            ToolTipText     =   "Valor da Receita"
            Top             =   240
            Width           =   1740
         End
         Begin VB.TextBox txtDeposito 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2055
            MaxLength       =   15
            TabIndex        =   12
            ToolTipText     =   "Valor da Receita"
            Top             =   240
            Width           =   1620
         End
         Begin SimpleCombo.Combo comContas 
            Height          =   315
            Left            =   4800
            TabIndex        =   13
            Top             =   720
            Width           =   3375
            _ExtentX        =   5953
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
         Begin rdActiveDate.ActiveDate actPagamento 
            Height          =   315
            Left            =   2040
            TabIndex        =   17
            Top             =   720
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            BackColor       =   16777215
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BackColor       =   16777215
            FontBold        =   -1  'True
            FontName        =   "MS Sans Serif"
            FontSize        =   8,25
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   11
            Left            =   4140
            TabIndex        =   23
            Top             =   1230
            Width           =   645
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Pagamento :"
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
            Index           =   8
            Left            =   885
            TabIndex        =   22
            Top             =   765
            Width           =   1140
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Cheque :"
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
            Index           =   10
            Left            =   1230
            TabIndex        =   21
            Top             =   1260
            Width           =   795
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Conta:"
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
            Index           =   9
            Left            =   4215
            TabIndex        =   20
            Top             =   750
            Width           =   570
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   7
            Left            =   3960
            TabIndex        =   19
            Top             =   240
            Width           =   825
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Número do Deposito:"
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
            Index           =   12
            Left            =   105
            TabIndex        =   18
            Top             =   240
            Width           =   1920
         End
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
         TabIndex        =   10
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
         TabIndex        =   9
         ToolTipText     =   "Valor da Receita em Dólares"
         Top             =   2205
         Width           =   1650
      End
   End
   Begin VB.Frame FrameFinancas 
      BackColor       =   &H00C0C0C0&
      Height          =   5535
      Index           =   3
      Left            =   -1020
      TabIndex        =   0
      Top             =   840
      Width           =   11775
      Begin VB.PictureBox PictureBgg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   10560
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   43
         Top             =   2760
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   10560
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   7
         Top             =   240
         Visible         =   0   'False
         Width           =   975
      End
      Begin MSComctlLib.ListView ListViewHoje 
         Height          =   2000
         Left            =   3140
         TabIndex        =   4
         Top             =   680
         Width           =   8415
         _ExtentX        =   14843
         _ExtentY        =   3545
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         AllowReorder    =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   14737632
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
         Height          =   5310
         Left            =   60
         TabIndex        =   3
         Top             =   120
         Width           =   3060
         _ExtentX        =   5398
         _ExtentY        =   9366
         _Version        =   393216
         ForeColor       =   0
         BackColor       =   14737632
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
         MonthRows       =   2
         MonthBackColor  =   14737632
         StartOfWeek     =   121831425
         TitleBackColor  =   12632256
         TitleForeColor  =   65535
         TrailingForeColor=   12632064
         CurrentDate     =   38610
      End
      Begin MSComctlLib.ListView ListViewAmanha 
         Height          =   2220
         Left            =   3140
         TabIndex        =   6
         Top             =   3220
         Width           =   8415
         _ExtentX        =   14843
         _ExtentY        =   3916
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         AllowReorder    =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   14737632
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
      Begin VB.Label LabelTotalAmanha 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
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
         Height          =   570
         Left            =   6240
         TabIndex        =   50
         Top             =   2680
         Width           =   3015
      End
      Begin VB.Label LabelTotalHoje 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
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
         Height          =   570
         Left            =   6120
         TabIndex        =   49
         Top             =   165
         Width           =   3015
      End
      Begin VB.Label LabelAmanha 
         BackColor       =   &H00C0C0C0&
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
         Height          =   555
         Left            =   3180
         TabIndex        =   5
         Top             =   2680
         Width           =   3015
      End
      Begin VB.Label LabelHoje 
         BackColor       =   &H00C0C0C0&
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
         Height          =   570
         Left            =   3060
         TabIndex        =   1
         Top             =   165
         Width           =   3015
      End
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   2
      Top             =   6375
      Width           =   12030
      _ExtentX        =   21220
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Financeiro_Contas.frx":7240
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nos Lançamentos.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Financeiro_Contas.frx":7B1C
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir um Lançamento.  [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Financeiro_Contas.frx":9C58
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Lançamento.  [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Financeiro_Contas.frx":A0B4
            Text            =   "F8_Novo"
            TextSave        =   "F8_Novo"
            Object.ToolTipText     =   "Limpar os campos para um novo Lançamento.  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":1035C
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair do Lançamento.  [ESC]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   3528
            MinWidth        =   3528
            Picture         =   "Financeiro_Contas.frx":107B0
            Object.ToolTipText     =   "Lançamento atual. / Quantidade de Lançamento."
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageListClientes 
      Left            =   0
      Top             =   600
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   15
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":10ACC
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":10F20
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":1123C
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":11558
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":119AC
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":175D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":18424
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":1A560
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":1A9B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":20C5C
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":210B0
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":21504
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":2166C
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":21F48
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Financeiro_Contas.frx":23C24
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   40
      Top             =   0
      Width           =   12030
      _ExtentX        =   21220
      _ExtentY        =   1482
      ButtonWidth     =   1826
      ButtonHeight    =   1429
      Wrappable       =   0   'False
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImageListClientes"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   17
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Primeiro"
            Key             =   "keyFirst"
            Object.ToolTipText     =   "Navega para o primeiro Registro"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPrevious"
            Object.ToolTipText     =   "Navega para o Registro anterior."
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próximo"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para o próximo Registro"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Último"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para o último Registro"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem dos  [F4]."
            ImageIndex      =   5
            Object.Width           =   1e-4
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nos   [F5]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir um cliente"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar um cliente"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para uma nova entrada de cliente"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Calendários"
            Key             =   "keyGrid"
            Object.ToolTipText     =   "Grade para visualizar clientes"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Feriados"
            Key             =   "keyFeriados"
            Object.ToolTipText     =   "Feriados no mês corrente"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair do Cadastro de Cliente"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FinanceiroContas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'Dim rstContas As New ADODB.Recordset
'Dim rstContasHoje As New ADODB.Recordset
'Dim rstContasAmanha As New ADODB.Recordset
'Dim rstLancamento As New ADODB.Recordset
'Dim rstEstabelecimento As New ADODB.Recordset
'Dim rstSubGrupo As New ADODB.Recordset
'Dim rstBancos As New ADODB.Recordset
'Dim rstFeriados As New ADODB.Recordset
'
'Dim SqlViewContas As String
'Dim SqlViewContasHoje As String
'Dim SqlViewContasAmanha As String
'Dim SqlViewLancamentos As String
'Dim SqlViewEstabelecimento As String
'Dim SqlViewSubGrupo As String
'Dim SqlViewBancos As String
'Dim SqlViewFeriados As String
'
'Dim LiContasHojeID As ListItem
'Dim LiContasAmanhaID As ListItem
'Dim LiLancamentoID As ListItem
'
'Dim DataAtual As Date
'
'Dim lSave As Boolean
'Dim FlagCalendario As Boolean
'Dim AncoraObjeto As Integer
'
'Private Sub SListViewHojeEAmanha(argLiveTomorrow As String)
'        Dim Criterio As String
'
'        ''on error Resume Next
'        Select Case argLiveTomorrow
'                 Case "Hoje": Let Criterio = "ID_Financas=" & Trim(Mid((ListViewHoje.SelectedItem.Key), 4, Len(ListViewHoje.SelectedItem.Key) - 3))
'                 Case "Amanha": Let Criterio = "ID_Financas=" & Trim(Mid((ListViewAmanha.SelectedItem.Key), 4, Len(ListViewAmanha.SelectedItem.Key) - 3))
'        End Select
'
'        SToNew
'        With rstContas
'               If .RecordCount > 0 Then .MoveFirst
'               .Find Criterio
'               If Not .EOF Then SToLoad
'        End With
'
'        With FrameFinancas(0)
'               .Left = 3140
'               .Visible = True
'        End With
'        comEstabelecimento.SetFocus
'End Sub
'
'Private Sub SToSearch(argCalendario As Boolean)
'          If argCalendario Then
'            pToSearchGenerality(1) = IIf(FlagCPR, "Financeiro_FinancasAPagar", "Financeiro_FinancasAReceber")
'            pToSearchGenerality(2) = Me.Name
'            pToSearchGenerality(3) = "Yes"
'          Else
'          End If
'
'          ToolsSearch.Show
'
'          S_EndOFMessage
'End Sub
'
'Private Sub SToHoliday()
'          Dim ListHoliday As String
'          Dim DateNow As String
'
'          Let SqlViewFeriados = "SELECT Tabela_Feriados.DiaMes, Tabela_Feriados.Descricao From Tabela_Feriados " & _
'                                        "WHERE ((Tabela_Feriados.FlagExclusao)=False) ORDER BY right(Tabela_Feriados.DiaMes,2)"
'          Set rstFeriados = CreateObject("ADODB.RecordSet")
'          Set rstFeriados.ActiveConnection = CnnConexao
'          rstFeriados.Open SqlViewFeriados, , adOpenKeyset, adCmdTable
'
'          S_Message "Carregando Feriados..."
'                           With rstFeriados
'                                  If .RecordCount > 0 Then
'                                     .MoveLast: .MoveFirst
'                                     Let DateNow = Right$(!DiaMes, 2)
'                                     Let ListHoliday = "em " & Choose(Val(Right$(!DiaMes, 2)), "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro") & vbCrLf
'                                     Do While Not .EOF
'                                                 ListHoliday = ListHoliday & !DiaMes & "-" & !Descricao & vbCrLf
'                                                 .MoveNext
'
'                                                 If Not .EOF Then
'                                                    If DateNow <> Right$(!DiaMes, 2) Then
'                                                       Let ListHoliday = ListHoliday & vbCrLf & "em " & Choose(Val(Right$(!DiaMes, 2)), "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro") & vbCrLf
'                                                       Let DateNow = Right$(!DiaMes, 2)
'                                                    End If
'                                                 End If
'                                      Loop
'                                  End If
'                                  .Close
'                                  Set rstFeriados = Nothing
'                         End With
'
'        MsgBox ListHoliday, vbOKOnly, "Lista de Feriados..."
'        MonthViewContas.SetFocus
'
'        S_EndOFMessage
'End Sub
'
'Private Sub SToFirstRegister(argFlag As Boolean)
'          If argFlag Then
'             MonthViewContas.Day = 1
'             Let DataAtual = CVDate("1/" & CStr(Month(DataAtual)) & "/" & CStr(Year(DataAtual)))
'             SGrades DataAtual
'          Else
'               if F_MoveRegister( rstContas, MOVE_FIRST, Me) Then SToLoad
'              SToLoad
'          End If
'End Sub
'
'Private Sub SToNextRegister(argFlag As Boolean)
'          If argFlag Then
'             If Month(DataAtual + 1) <> Month(DataAtual) Then MonthViewContas.Month = Month(DataAtual + 1)
'             MonthViewContas.Day = Day(DataAtual + 1)
'             Let DataAtual = (DataAtual + 1)
'             SGrades DataAtual
'          Else
'               if F_MoveRegister( rstContas, MOVE_FIRST, Me) Then SToLoad
'              SToLoad
'          End If
'End Sub
'
'Private Sub SToPreviousRegister(argFlag As Boolean)
'          If argFlag Then
'             If Month(DataAtual - 1) <> Month(DataAtual) Then MonthViewContas.Month = Month(DataAtual - 1)
'             MonthViewContas.Day = Day(DataAtual - 1)
'             Let DataAtual = (DataAtual - 1)
'             SGrades DataAtual
'          Else
'               if F_MoveRegister( rstContas, MOVE_FIRST, Me) Then SToLoad
'              SToLoad
'          End If
'End Sub
'
'Private Sub SToLastRegister(argFlag As Boolean)
'          If argFlag Then
'             MonthViewContas.Day = Day(F_LastDateOfMonth(DataAtual))
'             Let DataAtual = F_LastDateOfMonth(DataAtual)
'             SGrades DataAtual
'          Else
'               if F_MoveRegister( rstContas, MOVE_FIRST, Me) Then SToLoad
'              SToLoad
'          End If
'End Sub
'
'Private Sub SLancamentos()
'        S_Message "Estabelecendo conexão com a Base..."
'                      If FlagCPR Then
'                         Let SqlViewLancamentos = "SELECT Financeiro_Financas.ID_Financas, Cadastro_Clientes." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.Valor " & _
'                                                             "FROM Financeiro_Financas " & _
'                                                             "INNER JOIN Cadastro_Clientes ON Financeiro_Financas.ID_Estabelecimento = Cadastro_Clientes.ID_Cliente " & _
'                                                             "WHERE (((Financeiro_Financas.FlagOperacao)=True) AND ((Financeiro_Financas.FlagExclusao)=False));"
'                      Else
'                         Let SqlViewLancamentos = "SELECT Financeiro_Financas.ID_Financas, Cadastro_Fornecedor." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & " AS Estabelecimento, Financeiro_Financas.Documento, Financeiro_Financas.DataVencimento, Financeiro_Financas.Valor " & _
'                                                             "FROM Financeiro_Financas " & _
'                                                             "INNER JOIN Cadastro_Clientes ON Financeiro_Financas.ID_Estabelecimento = Cadastro_Fornecedor.ID_Fornecedor " & _
'                                                             "WHERE (((Financeiro_Financas.FlagOperacao)=True) AND ((Financeiro_Financas.FlagExclusao)=False));"
'                      End If
'                      rstLancamento.Close
'                      Set rstLancamento = CreateObject("ADODB.RecordSet")
'                      Set rstLancamento.ActiveConnection = CnnConexao
'                      rstLancamento.Open SqlViewLancamentos, , adOpenKeyset, adCmdTable
'
'        S_Message "Cria o cabecalho..."
'                        With ListViewLancamento
'                               .ColumnHeaders.Clear
'                               .ListItems.Clear
'                               .ColumnHeaders.Add , , "ID", 0
'                               .ColumnHeaders.Add , , "Estabelecimento", 1500, lvwColumnLeft
'                               .ColumnHeaders.Add , , "Documento", 2000, lvwColumnLeft
'                               .ColumnHeaders.Add , , "Vencimento", 2200, lvwColumnCenter
'                               .ColumnHeaders.Add , , "Valor", 1500, lvwColumnRight
'                        End With
'
'                        With rstLancamento
'                               If .RecordCount > 0 Then
'                                    .MoveLast
'                                    .MoveFirst
'                                    Do While Not .EOF
'                                                Set LiLancamentoID = ListViewLancamento.ListItems.Add(, "ID" & Str(!ID_Financas), !ID_Financas)
'                                                LiLancamentoID.SubItems(1) = IIf(IsNull(!Estabelecimento), vbNullString, !Estabelecimento)
'                                                LiLancamentoID.SubItems(2) = IIf(IsNull(!Documento), vbNullString, !Documento)
'                                                LiLancamentoID.SubItems(3) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
'                                                LiLancamentoID.SubItems(4) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
'
'                                                .MoveNext
'                                     Loop
'                                End If
'                   End With
'                   S_ListViewColor Me, ListViewLancamento, PictureBg
'
'GoSListViewGrades:
'              S_EndOFMessage
'End Sub
'
'Private Sub SToKeyPress()
'          Select Case LCase(Screen.ActiveControl.Name)
'                   Case "txtdocumento": butTable.Value = True
'          End Select
'End Sub
'
'Private Sub SToLoad()
'           If IniToEnvironmentTratamentoDeErros Then
'              'on error GoTo 0
'           Else
'               'on error GoTo errGoSToLoad
'           End If
'
'          With rstContas
'                 If .BOF Then GoTo GoSToLoad
'                 If .EOF Then GoTo GoSToLoad
'
'                 txtIDFinancas.Text = !ID_Financas
'                 If Not IsNull(!ID_Estabelecimento) Then comEstabelecimento.ID = !ID_Estabelecimento
'                 If Not IsNull(!Documento) Then txtDocumento.Text = !Documento
'                 If Not IsNull(!Tipo) Then comTipo.Text = !Tipo
'                 If Not IsNull(!ID_SubGrupo) Then comSubGrupo.ID = !ID_SubGrupo
'                 If Not IsNull(!DataCadastro) Then actRegistro.Text = !DataCadastro
'                 If Not IsNull(!Valor) Then txtValor.Text = !Valor
'                 If Not IsNull(!DataPrevisao) Then actPrevisao.Text = !DataPrevisao
'                 If Not IsNull(!DataVencimento) Then actVencimento.Text = !DataVencimento
'
'                 If Not IsNull(!Deposito) Then txtDeposito.Text = !Deposito
'                 If Not IsNull(!ValorPago) Then txtValorPago.Text = !ValorPago
'                 If Not IsNull(!ID_Conta) Then comContas.ID = !ID_Conta
'                 If Not IsNull(!NumeroCheque) Then txtCheque.Text = !NumeroCheque
'                 If Not IsNull(!Objeto) Then txtObjeto.Text = !Objeto
'
'                 If !FlagStatus Then
'                    ImageIcones(1).Visible = True
'                    ImageIcones(2).Visible = False
'                 Else
'                    ImageIcones(1).Visible = False
'                    ImageIcones(2).Visible = True
'                 End If
'        End With
'
'GoSToLoad:
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToLoad:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SPosicionamento()
'          With rstContas
'                 If Not .BOF Or Not .EOF Then
'                    If IniPositioningFirstRegister Then
'                       If .RecordCount > 0 Then .MoveFirst: SToLoad
'                    ElseIf IniPositioningLastRegister Then
'                            If .RecordCount > 0 Then .MoveLast: SToLoad
'                    Else
'                       SToNew
'                    End If
'                 End If
'          End With
'End Sub
'
'Private Sub SToSave()
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToSave
'        End If
'
'        Dim IDFinancas As Integer
'        Dim Resposta As Boolean
'
'        S_Message "Consistindo dos dados para gravação..."
'                    If Not FFinancas("Documento") Then GoTo GoSToSave
'                    If Not FFinancas("Valor") Then GoTo GoSToSave
'                    If Not FFinancas("Vencimento") Then GoTo GoSToSave
'
'                    If Trim(txtIDFinancas.Text) <> vbNullString Then
'                        If Not FFinancas("ValorPago") Then GoTo GoSToSave
'                        If Not FFinancas("Pagamento") Then GoTo GoSToSave
'                    End If
'
'                    S_Message "Gravando..."
'                                     With rstContas
'                                            If Trim(txtIDFinancas.Text) = vbNullString Then
'                                               .AddNew
'                                            Else
'                                                If .RecordCount > 0 Then .MoveFirst
'                                                .Find "ID_Financas=" & txtIDFinancas.Text
'                                                If Not .EOF Then
'                                                   If MsgBox("Lançamento já existe, Deseja altera-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
'                                                Else
'                                                    .AddNew
'                                                End If
'                                             End If
'
'                                            'aba 0
'                                            !ID_Estabelecimento = comEstabelecimento.ID
'                                            !Documento = IIf(Trim(txtDocumento.Text) = vbNullString, Null, txtDocumento.Text)
'                                            !Tipo = IIf(Trim(comTipo.Text) = vbNullString, Null, comTipo.Text)
'                                            !ID_SubGrupo = comSubGrupo.ID
'                                            If Not IsNull(!DataCadastro) Then !DataCadastro = IIf(Trim(actRegistro.Text) = vbNullString, Null, actRegistro.Text)
'                                            !Valor = CDbl(IIf(Trim(txtValor.Text) = vbNullString, "0", txtValor.Text))
'                                            !DataPrevisao = IIf(Trim(actPrevisao.Text) = vbNullString, Null, actPrevisao.Text)
'                                            !DataVencimento = IIf(Trim(actVencimento.Text) = vbNullString, Null, actVencimento.Text)
'
'                                            If Trim(txtIDFinancas.Text) <> vbNullString Then
'                                                !Deposito = IIf(Trim(txtDeposito.Text) = vbNullString, Null, txtDeposito.Text)
'                                                !ValorPago = IIf(Trim(txtValorPago.Text) = vbNullString, Null, txtValorPago.Text)
'                                                !DataPrevisao = IIf(actPrevisao.Text = vbNullString, Null, actPrevisao.Text)
'                                                !DataPagamento = IIf(actPagamento.Text = vbNullString, Null, actPagamento.Text)
'                                                !ID_Conta = comContas.ID
'                                                !NumeroCheque = IIf(Trim(txtCheque.Text) = vbNullString, Null, txtCheque.Text)
'                                                !Objeto = IIf(Trim(txtObjeto.Text) = vbNullString, vbNullString, txtObjeto.Text)
'                                            End If
'                                            !FlagOperacao = FlagCPR
'                                            .Update
'                                            Rem ***
'
'                                            SPosicionamento
'                                            SLancamentos
'                                  End With
'
'GoSToSave:
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToSave:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToSave", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SCombos()
'          S_Message "Carregando clientes..."
'                        With rstEstabelecimento
'                               If .RecordCount > 0 Then
'                                  .MoveLast
'                                  .MoveFirst
'                                  comEstabelecimento.DataArray = .GetRows(.RecordCount)
'                               Else
'                                  comEstabelecimento.DataArray = Empty
'                               End If
'                               .Close
'                               Set rstEstabelecimento = Nothing
'                         End With
'
'       S_Message "Carregando SubGrupo..."
'                        With rstSubGrupo
'                               If .RecordCount > 0 Then
'                                  .MoveLast
'                                  .MoveFirst
'                                  comSubGrupo.DataArray = .GetRows(.RecordCount)
'                               Else
'                                  comSubGrupo.DataArray = Empty
'                               End If
'                               .Close
'                               Set rstSubGrupo = Nothing
'                         End With
'
'       S_Message "Carregando Bancos..."
'                        With rstBancos
'                               If .RecordCount > 0 Then
'                                  .MoveLast
'                                  .MoveFirst
'                                  comContas.DataArray = .GetRows(.RecordCount)
'                               Else
'                                  comContas.DataArray = Empty
'                               End If
'                               .Close
'                               Set rstBancos = Nothing
'                         End With
'
'       S_Message "Tipo..."
'                       With comTipo
'                              .Clear
'                              .AddItem "AND" 'Anotação não Documentada
'                              .AddItem "AD" 'Anotação Documentada
'                       End With
'
'        S_EndOFMessage
'End Sub
'
'Private Function FFinancas(argFields As String) As Boolean
'        Dim Flag As Boolean
'
'        Let Flag = True
'
'        Select Case argFields
'               Case "Documento"
'                      If Trim(txtDocumento.Text) = vbNullString Then
'                         S_ErroBox "Documento não informado...", _
'                                       "Informe o DOCUMENTO que esta(rá) " & IIf(FlagCPR, "Recebendo", "Pagando"), _
'                                       "Validação de Campos"
'                         Flag = False
'                      End If
'               Case "Valor"
'                      If Trim(txtValor.Text) = vbNullString Then
'                         S_ErroBox "Valor não informado...", _
'                                       "Informe o VALOR que esta(rá) " & IIf(FlagCPR, "Recebendo", "Pagando"), _
'                                       "Validação de Campos"
'                         Flag = False
'                      Else
'                          txtValor.Text = Format(txtValor.Text, cMaskCurrency)
'                      End If
'               Case "Vencimento"
'                      With actVencimento
'                             If Trim(.Text) = vbNullString Then
'                                S_ErroBox "Data de Vencimento não informada...", _
'                                              "Informe a Data de VENCIMENTO do documento que esta(rá) " & IIf(FlagCPR, "Recebendo", "Pagando"), _
'                                              "Validação de Campos"
'                                Flag = False
'                             Else
'                                ' final de semana
'                                If Is_Holidays(.Text) Then
'                                   If IniHolidayAfter Then
'                                      .Text = F_NewDate(.Text, "+")
'                                   ElseIf IniHolidayBefore Then
'                                           .Text = F_NewDate(.Text, "-")
'                                   ElseIf IniHolidayToAccept Then
'                                           Flag = True
'                                   End If
'                               ElseIf Is_EndOFWeek(.Text) Then
'                                       If MsgBox("Final de Semana..." & vbCrLf & "A data informada está num Final de Semana, Deseja aceitar mesmo assim ?", _
'                                                     vbYesNo + vbInformation + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                                                     "Validação de Datas") = vbNo Then
'                                          ' final de semana
'                                          If IniHolidayAfter Then
'                                             .Text = F_EndOFWeek(.Text, "+")
'                                          ElseIf IniHolidayBefore Then
'                                                  .Text = F_EndOFWeek(.Text, "-")
'                                          ElseIf IniHolidayToAccept Then
'                                                  Flag = True
'                                          End If
'                                       End If
''                               ElseIf CDate(.Text) < Date Then
''                                       S_ErroBox "Data MENOR que atual...", _
''                                                     "A data de Vencimento MENOR que a data atual...", _
''                                                     "Validação de Campos."
''                                       Flag = False
'                               End If
'                           End If
'                    End With
'               Case "ValorPago"
'                      If Trim(txtValorPago.Text) = vbNullString Then
'                         S_ErroBox "Valor Pago não informado...", _
'                                       "Informe o VALOR PAGO que esta(rá) " & IIf(FlagCPR, "Recebendo", "Pagando"), _
'                                       "Validação de Campos"
'                         Flag = False
'                      Else
'                          txtValorPago.Text = Format(txtValorPago.Text, cMaskCurrency)
'                      End If
'               Case "Pagamento"
'                      With actPagamento
'                             If Trim(.Text) = vbNullString Then
'                                S_ErroBox "Data de Pagamento não informada...", _
'                                              "Informe a Data de PAGAMENTO do documento que esta(rá) " & IIf(FlagCPR, "Recebendo", "Pagando"), _
'                                              "Validação de Campos"
'                                 Flag = False
'                            Else
'                                ' final de semana
'                                If Is_Holidays(.Text) Then
'                                   If IniHolidayAfter Then
'                                      .Text = F_NewDate(.Text, "+")
'                                   ElseIf IniHolidayBefore Then
'                                           .Text = F_NewDate(.Text, "-")
'                                   ElseIf IniHolidayToAccept Then
'                                           Flag = True
'                                   End If
'                               ElseIf Is_EndOFWeek(.Text) Then
'                                       If MsgBox("Final de Semana..." & vbCrLf & "A data informada está num Final de Semana, Deseja aceitar mesmo assim ?", _
'                                                     vbYesNo + vbInformation + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                                                     "Validação de Datas") = vbNo Then
'                                          ' final de semana
'                                          If IniHolidayAfter Then
'                                             .Text = F_EndOFWeek(.Text, "+")
'                                          ElseIf IniHolidayBefore Then
'                                                  .Text = F_EndOFWeek(.Text, "-")
'                                          ElseIf IniHolidayToAccept Then
'                                                  Flag = True
'                                          End If
'                                       End If
'                               ElseIf CDate(.Text) < Date Then
'                                       S_ErroBox "Data MENOR que atual...", _
'                                                     "A data de Vencimento MENOR que a data atual...", _
'                                                     "Validação de Campos."
'                                       Flag = False
'                               End If
'                           End If
'                    End With
'        End Select
'
'        If Not Flag Then
'           Select Case argFields
'                    Case "Documento": txtDocumento.SetFocus
'                    Case "Valor": txtValor.SetFocus
'                    Case "Vencimento": actVencimento.SetFocus
'                    Case "ValorPago": txtValorPago.SetFocus
'                    Case "Pagamento": actPagamento.SetFocus
'           End Select
'        End If
'        FFinancas = Flag
'
'End Function
'
'Private Sub SToExit()
'          Unload Me
'End Sub
'
'Private Sub SGrades(argDateIs As Date)
'          LabelHoje.Caption = " " & Format(argDateIs, cMaskDateFour)
'          LabelAmanha.Caption = " " & Format(argDateIs + 1, cMaskDateFour)
'
'            S_Message "Carregando os lançamentos..."
'                            Let SqlViewContas = "Select * From Financeiro_Financas " & _
'                                                        "Where (((Financeiro_Financas.FlagOperacao)=" & IIf(FlagCPR, "True", "False") & ") and ((Financeiro_Financas.FlagExclusao)=False))"
'                            Let SqlViewContasHoje = "Select * From Financeiro_Financas " & _
'                                                              "Where Financeiro_Financas.FlagOperacao=" & IIf(FlagCPR, "True", "False") & " and Financeiro_Financas.DataVencimento=#" & Format(argDateIs, cMaskDateSql) & "# and Financeiro_Financas.FlagExclusao=False " & _
'                                                              "Order By Financeiro_Financas.DataVencimento"
'                            Let SqlViewContasAmanha = "Select * From Financeiro_Financas " & _
'                                                                   "Where Financeiro_Financas.FlagOperacao=" & IIf(FlagCPR, "True", "False") & " and Financeiro_Financas.DataVencimento=#" & Format(argDateIs + 1, cMaskDateSql) & "# and Financeiro_Financas.FlagExclusao=False " & _
'                                                                   "Order By Financeiro_Financas.DataVencimento"
'
'            S_Message "Estabelecendo comunicação com o servidor.."
'                           rstContas.Close
'                           Set rstContas = CreateObject("ADODB.RecordSet")
'                           Set rstContas.ActiveConnection = CnnConexao
'                           rstContas.Open SqlViewContas, , adOpenKeyset, adCmdTable
'
'                           rstContasHoje.Close
'                           Set rstContasHoje = CreateObject("ADODB.RecordSet")
'                           Set rstContasHoje.ActiveConnection = CnnConexao
'                           rstContasHoje.Open SqlViewContasHoje, , adOpenKeyset, adCmdTable
'
'                           rstContasAmanha.Close
'                           Set rstContasAmanha = CreateObject("ADODB.RecordSet")
'                           Set rstContasAmanha.ActiveConnection = CnnConexao
'                           rstContasAmanha.Open SqlViewContasAmanha, , adOpenKeyset, adCmdTable
'
'            With FrameFinancas(0)
'                  .Left = 3140
'                  .Visible = False
'            End With
'            SListViewGrades
'
'            S_EndOFMessage
'End Sub
'
'Private Sub SToNew()
'        Dim Controles As Control
'
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToNew
'        End If
'
'        S_Message "Limpando campos para novas entradas..."
'                        For Each Controles In Me.Controls
'                            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
'                        Next
'                        comEstabelecimento.ID = 0
'                        comSubGrupo.ID = 0
'                        comTipo.Text = vbNullString
'                        actRegistro.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
'                        actVencimento.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
'                        actPagamento.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
'                        comContas.ID = 0
'
'                        SGrades Date
'                        S_ShotCutKey IniToShowShortcutKeyboardKeys, rstContas.AbsolutePosition, rstContas.RecordCount, Me
'                        With FrameFinancas(0)
'                              .Height = 5420
'                              .Left = 3220
'                              .Top = 940
'                              .Width = 8595
'                              .Visible = True
'                        End With
'
'                        With FrameFinancas(4)
'                               .Height = 1695
'                               .Left = 120
'                               .Top = 3600
'                               .Width = 8355
'                               .Visible = True
'                        End With
'                        comEstabelecimento.SetFocus
'
'        Let lSave = False: S_Buttom "IO", lSave, Me
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToNew:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToNew", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SListViewGrades()
'        Dim TotalHoje As Currency
'        Dim TotalAmanha As Currency
'
'        LabelTotalHoje.Caption = "0,00"
'        LabelTotalAmanha.Caption = "0,00"
'
'        S_Message "Cria o cabecalho..."
'                        With ListViewHoje
'                               .ColumnHeaders.Clear
'                               .ListItems.Clear
'                               .ColumnHeaders.Add , , "ID", 0
'                               .ColumnHeaders.Add , , "Data", 1500, lvwColumnLeft
'                               .ColumnHeaders.Add , , "Documento", 2000, lvwColumnLeft
'                               .ColumnHeaders.Add , , "Valor", 2200, lvwColumnRight
'                               .ColumnHeaders.Add , , IIf(FlagCPR, "Parcelamento", "Nro Cheque"), 1500, lvwColumnRight
'                        End With
'
'                        With ListViewAmanha
'                               .ColumnHeaders.Clear
'                               .ListItems.Clear
'                               .ColumnHeaders.Add , , "ID", 0
'                               .ColumnHeaders.Add , , "Data", 1500, lvwColumnLeft
'                               .ColumnHeaders.Add , , "Documento", 2000, lvwColumnLeft
'                               .ColumnHeaders.Add , , "Valor", 2200, lvwColumnRight
'                               .ColumnHeaders.Add , , IIf(FlagCPR, "Parcelamento", "Nro Cheque"), 1500, lvwColumnRight
'                        End With
'
'                        With rstContasHoje
'                               If .RecordCount > 0 Then
'                                    .MoveLast
'                                    .MoveFirst
'                                    Do While Not .EOF
'                                                Set LiContasHojeID = ListViewHoje.ListItems.Add(, "ID" & Str(!ID_Financas), !ID_Financas)
'                                                LiContasHojeID.SubItems(1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
'                                                LiContasHojeID.SubItems(2) = IIf(IsNull(!Documento), vbNullString, !Documento)
'                                                LiContasHojeID.SubItems(3) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
'                                                LiContasHojeID.SubItems(4) = IIf(IsNull(!NumeroCheque), vbNullString, !NumeroCheque)
'
'                                                Let TotalHoje = TotalHoje + !Valor
'
'                                                .MoveNext
'                                     Loop
'                                End If
'                   End With
'                   S_ListViewColor Me, ListViewHoje, PictureBg
'                   LabelTotalHoje.Caption = Format(TotalHoje, cMaskCurrency)
'
'                   With rstContasAmanha
'                          If .RecordCount = 0 Then GoTo GoSListViewGrades
'                          .MoveLast
'                          .MoveFirst
'                          Do While Not .EOF
'                                      Set LiContasAmanhaID = ListViewAmanha.ListItems.Add(, "ID" & Str(!ID_Financas), !ID_Financas)
'                                      LiContasAmanhaID.SubItems(1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
'                                      LiContasAmanhaID.SubItems(2) = IIf(IsNull(!Documento), vbNullString, !Documento)
'                                      LiContasAmanhaID.SubItems(3) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
'                                      LiContasAmanhaID.SubItems(4) = IIf(IsNull(!NumeroCheque), vbNullString, !NumeroCheque)
'
'                                      Let TotalAmanha = TotalAmanha + !Valor
'
'                                       .MoveNext
'                            Loop
'                 End With
'                 S_ListViewColor Me, ListViewAmanha, PictureBgg
'                 LabelTotalAmanha.Caption = Format(TotalAmanha, cMaskCurrency)
'
'GoSListViewGrades:
'              S_EndOFMessage
'End Sub
'
'Private Sub actPagamento_Change()
'       lSave = False: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub actPagamento_GotFocus()
'        With actPagamento
'               .SelLength = Len(.Text)
'               .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub actPagamento_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FFinancas("Pagamento") Then comContas.SetFocus
'        End If
'End Sub
'
'Private Sub actPagamento_LostFocus()
'        actPagamento.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub actPrevisao_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub actPrevisao_GotFocus()
'        With actPrevisao
'               .SelLength = Len(.Text)
'               .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub actPrevisao_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then actVencimento.SetFocus
'End Sub
'
'Private Sub actPrevisao_LostFocus()
'        actPrevisao.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub actRegistro_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub actRegistro_GotFocus()
'        With actRegistro
'               .SelLength = Len(.Text)
'               .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub actRegistro_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtValor.SetFocus
'End Sub
'
'Private Sub actRegistro_LostFocus()
'        actRegistro.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub actVencimento_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub actVencimento_GotFocus()
'        With actVencimento
'               .SelLength = Len(.Text)
'               .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub actVencimento_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FFinancas("Vencimento") Then
'              If IniRegisterFieldLast Then SToSave
'           End If
'        End If
'End Sub
'
'Private Sub actVencimento_LostFocus()
'        actVencimento.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub butTable_Click()
'        pToSearchGenerality(1) = "Busca_TabelaPadraoLancamento"
'        pToSearchGenerality(2) = Me.Name
'        pToSearchGenerality(3) = "PadraoLancamento"
'        pToSearchGenerality(4) = txtDocumento.Text
'        pToSearchGenerality(5) = "0"
'
'        ToolsSearchSimples.Show
'End Sub
'
'Private Sub comContas_GotFocus()
'       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
'End Sub
'
'Private Sub comContas_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtCheque.SetFocus
'End Sub
'
'Private Sub comEstabelecimento_GotFocus()
'       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
'End Sub
'
'Private Sub comEstabelecimento_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtDocumento.SetFocus
'End Sub
'
'Private Sub comSubGrupo_GotFocus()
'       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
'End Sub
'
'Private Sub comSubGrupo_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then actRegistro.SetFocus
'End Sub
'
'Private Sub comTipo_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub comTipo_GotFocus()
'        With comTipo
'               .SelLength = Len(.Text)
'               .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub comTipo_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then comSubGrupo.SetFocus
'End Sub
'
'Private Sub comTipo_LostFocus()
'        comTipo.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub Form_KeyPress(KeyAscii As Integer)
'        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
'        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
'        Let lSave = True
'End Sub
'
'Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
'        Select Case KeyCode
'               Case vbKeyF3: SToKeyPress
'               'Case vbKeyF4: SToReport
'               Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch FlagCalendario
'               'Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
'               'Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
'               Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew
'               Case vbKeyHome: If Shift = 1 Then SToNextRegister FlagCalendario
'               Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister FlagCalendario
'               Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister FlagCalendario
'               Case vbKeyPageDown: If Shift = 1 Then SToLastRegister FlagCalendario
'               Case vbKeyEscape: SToExit
'               Case vbKeyControl
'                      Let AncoraObjeto = AncoraObjeto + 1
'                      Select Case AncoraObjeto
'                               Case 1: MonthViewContas.SetFocus
'                               Case 2: ListViewHoje.SetFocus
'                               Case 3: ListViewAmanha.SetFocus
'                               Case Else
'                                      AncoraObjeto = 1
'                                      MonthViewContas.SetFocus
'                      End Select
'        End Select
'End Sub
'
'Private Sub Form_Load()
'        S_Message "IniAcionando Janela de Clientes..."
'                        S_CenterFormsSon GestaoEmpresarial, FinanceiroContas, 800
'                        If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'                        Me.Caption = "(Finanças) Contas a " & IIf(FlagCPR, "Receber", "Pagar")
'                        Show
'
'                        S_Message "Verificar tabelas"
'                                       If Not F_ResearchTables("Financeiro_Financas") Then GoTo GoForm_Load
'                                       If Not F_ResearchTables("Cadastro_Clientes") Then GoTo GoForm_Load
'                                       If Not F_ResearchTables("Cadastro_Fornecedor") Then GoTo GoForm_Load
'                                       If Not F_ResearchTables("SP_SubGrupoCode") Then GoTo GoForm_Load
'                                       If Not F_ResearchTables("SP_SubGrupo") Then GoTo GoForm_Load
'                                       If Not F_ResearchTables("Cadastro_AgenciasContas") Then GoTo GoForm_Load
'                                       If Not F_ResearchTables("Tabela_Feriados") Then GoTo GoForm_Load
'
'                        S_Message "Carregando os lançamentos..."
'                                        Let SqlViewContas = "Select * From Financeiro_Financas " & _
'                                                                    "Where (((Financeiro_Financas.FlagOperacao)=" & IIf(FlagCPR, "True", "False") & ") and ((Financeiro_Financas.FlagExclusao)=False))"
'                                        Let SqlViewContasHoje = "Select * From Financeiro_Financas " & _
'                                                                          "Where Financeiro_Financas.FlagOperacao=" & IIf(FlagCPR, "True", "False") & " and Financeiro_Financas.DataVencimento=#" & Format(Date, cMaskDateSql) & "# and Financeiro_Financas.FlagExclusao=False " & _
'                                                                          "Order By Financeiro_Financas.DataVencimento"
'                                        Let SqlViewContasAmanha = "Select * From Financeiro_Financas " & _
'                                                                               "Where Financeiro_Financas.FlagOperacao=" & IIf(FlagCPR, "True", "False") & " and Financeiro_Financas.DataVencimento=#" & Format(Date + 1, cMaskDateSql) & "# and Financeiro_Financas.FlagExclusao=False " & _
'                                                                               "Order By Financeiro_Financas.DataVencimento"
'                                        Let SqlViewLancamentos = "Select * From Financeiro_Financas " & _
'                                                                             "Where Financeiro_Financas.FlagOperacao=" & IIf(FlagCPR, "True", "False") & " and Financeiro_Financas.DataCadastro=#" & Format(Date, cMaskDateSql) & "# and Financeiro_Financas.FlagExclusao=False"
'                                        If FlagCPR Then
'                                            Let SqlViewEstabelecimento = "Select Cadastro_Clientes.ID_Cliente, Cadastro_Clientes." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & _
'                                                                              " FROM Cadastro_Clientes Where ((Cadastro_Clientes.FlagExclusao)=False)"
'                                        Else
'                                            Let SqlViewEstabelecimento = "Select Cadastro_Fornecedor.ID_Fornecedor, Cadastro_Fornecedor." & IIf(IniToShowNameShotCut, "Fantasia", "Nome") & _
'                                                                                    " FROM Cadastro_Fornecedor Where ((Cadastro_Fornecedor.FlagExclusao)=False)"
'                                        End If
'                                        Let SqlViewSubGrupo = IIf(IniToShowComboCode, "SP_SubGrupoCode", "SP_SubGrupo")
'                                        Let SqlViewBancos = "SELECT Cadastro_AgenciasContas.ID_Conta, Cadastro_AgenciasContas.NumeroConta & '/' & Cadastro_Agencias.NroAgencia & '/' &  Cadastro_Bancos.Numero as NroAgBa " & _
'                                                                     "FROM (Cadastro_AgenciasContas " & _
'                                                                     "INNER JOIN Cadastro_Agencias ON Cadastro_AgenciasContas.ID_Agencia = Cadastro_Agencias.ID_Agencia) INNER JOIN Cadastro_Bancos ON Cadastro_Agencias.ID_Banco = Cadastro_Bancos.ID_Bancos " & _
'                                                                     "WHERE (((Cadastro_AgenciasContas.FlagExclusao)=False))"
'
'                        S_Message "Estabelecendo comunicação com o servidor.."
'                                       Set rstContas = CreateObject("ADODB.RecordSet")
'                                       Set rstContas.ActiveConnection = CnnConexao
'                                       rstContas.Open SqlViewContas, , adOpenKeyset, adCmdTable
'
'                                       Set rstContasHoje = CreateObject("ADODB.RecordSet")
'                                       Set rstContasHoje.ActiveConnection = CnnConexao
'                                       rstContasHoje.Open SqlViewContasHoje, , adOpenKeyset, adCmdTable
'
'                                       Set rstContasAmanha = CreateObject("ADODB.RecordSet")
'                                       Set rstContasAmanha.ActiveConnection = CnnConexao
'                                       rstContasAmanha.Open SqlViewContasAmanha, , adOpenKeyset, adCmdTable
'
'                                       Set rstLancamento = CreateObject("ADODB.RecordSet")
'                                       Set rstLancamento.ActiveConnection = CnnConexao
'                                       rstLancamento.Open SqlViewLancamentos, , adOpenKeyset, adCmdTable
'
'                                       Set rstEstabelecimento = CreateObject("ADODB.RecordSet")
'                                       Set rstEstabelecimento.ActiveConnection = CnnConexao
'                                       rstEstabelecimento.Open SqlViewEstabelecimento, , adOpenKeyset, adCmdTable
'
'                                       Set rstSubGrupo = CreateObject("ADODB.RecordSet")
'                                       Set rstSubGrupo.ActiveConnection = CnnConexao
'                                       rstSubGrupo.Open SqlViewSubGrupo, , adOpenKeyset, adCmdTable
'
'                                       Set rstBancos = CreateObject("ADODB.RecordSet")
'                                       Set rstBancos.ActiveConnection = CnnConexao
'                                       rstBancos.Open SqlViewBancos, , adOpenKeyset, adCmdTable
'
'                        SCombos
'                        SListViewGrades
'                        SLancamentos
'                        Let FlagCalendario = True
'                        Let DataAtual = Date
'
'                        S_Message "Configuraçao local..."
'                                        If IniRegisterSuportShortcutKey Then
'                                           If Not StatusBarShotCut.Visible Then Me.Height = Me.Height + StatusBarShotCut.Height
'                                        Else
'                                            Me.Height = Me.Height - StatusBarShotCut.Height
'                                        End If
'                                        StatusBarShotCut.Visible = IniToShowShortcutKeyboardKeys
'                                        S_ShotCutKey IniToShowShortcutKeyboardKeys, rstContas.AbsolutePosition, rstContas.RecordCount, Me
'                                        Let lSave = False: S_Buttom "IO", lSave, Me
'                                        Let AncoraObjeto = 1
'
'                        With MonthViewContas
'                               .Year = Year(Now)
'                               .Month = Month(Now)
'                               .SetFocus
'                        End With
'
'        S_EndOFMessage
'        Exit Sub
'
'GoForm_Load:
'           S_ErroBox "Tabela não existe...", _
'                         "Foi verificado a falta de uma tabela...", _
'                         "Verificação de Tabelas..."
'           S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'End Sub
'
'Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'           'on error Resume Next
'
'           If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
'
'           If IniRegisterFieldLast And lSave Then SToSave
'
'           S_Message "Fechando as Tabelas"
'                        rstContas.Close
'                        Set rstContas = Nothing
'                        rstContasHoje.Close
'                        Set rstContasHoje = Nothing
'                        rstContasAmanha.Close
'                        Set rstContasAmanha = Nothing
'                        rstLancamento.Close
'                        Set rstLancamento = Nothing
'
'        If IniActionStartWindows Then
'           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
'        End If
'
'        S_EndOFMessage
'End Sub
'
'Private Sub ListViewHoje_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
'          S_SortKeyListView ListViewHoje, ColumnHeader.Index - 1
'End Sub
'
'Private Sub ListViewHoje_DblClick()
'          SListViewHojeEAmanha "Hoje"
'End Sub
'
'Private Sub ListViewHoje_KeyPress(KeyAscii As Integer)
'         If KeyAscii = vbKeyReturn Then SListViewHojeEAmanha "Hoje"
'End Sub
'
'Private Sub ListViewAmanha_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
'          S_SortKeyListView ListViewAmanha, ColumnHeader.Index - 1
'End Sub
'
'Private Sub ListViewAmanha_DblClick()
'          SListViewHojeEAmanha "Amanha"
'End Sub
'
'Private Sub ListViewAmanha_KeyPress(KeyAscii As Integer)
'         If KeyAscii = vbKeyReturn Then SListViewHojeEAmanha "Amanha"
'End Sub
'
'Private Sub MonthViewContas_DateClick(ByVal DateClicked As Date)
'          Let DataAtual = DateClicked
'          SGrades DateClicked
'End Sub
'
'Private Sub MonthViewContas_GetDayBold(ByVal StartDate As Date, ByVal Count As Integer, State() As Boolean)
'          Dim rstMarcarData As New ADODB.Recordset
'          Dim SqlViewMarcarData As String
'
'          S_Message "Marcar as data que tenham Lançamentos"
'                          Let SqlViewMarcarData = "SELECT DISTINCT Financeiro_Financas.DataVencimento From Financeiro_Financas " & _
'                                                             "WHERE (((Financeiro_Financas.FlagExclusao)=False) AND ((Financeiro_Financas.FlagOperacao)=" & IIf(FlagCPR, "True", "False") & "))"
'                          Set rstMarcarData = CreateObject("ADODB.RecordSet")
'                          Set rstMarcarData.ActiveConnection = CnnConexao
'                          rstMarcarData.Open SqlViewMarcarData, , adOpenKeyset, adCmdTable
'                          With rstMarcarData
'                                 If .RecordCount = 0 Then GoTo GoMontViewContas
'                                 Do While Not .EOF
'                                              If (!DataVencimento - StartDate) >= 1 Then
'                                                 State(!DataVencimento - StartDate) = True
'                                              End If
'
'                                              .MoveNext
'                                 Loop
'                                 .Close
'                          End With
'                          Set rstMarcarData = Nothing
'
'GoMontViewContas:
'               S_EndOFMessage
'End Sub
'
'Private Sub MonthViewContas_KeyPress(KeyAscii As Integer)
'          If KeyAscii = vbKeyReturn Then
'             Let DataAtual = MonthViewContas.Value
'             SGrades MonthViewContas.Value
'          End If
'End Sub
'
'Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
'        Select Case Button.Key
'               Case "keyExit": SToExit
'               Case "keyNew": SToNew
'               Case "keyFeriados": SToHoliday
'               Case "keyGrid": SGrades Date
'               Case "keySave": SToSave
'               'Case "keyExclude": SToExclude
'               Case "keySearch": SToSearch FlagCalendario
'               'Case "keyReport": SToReport
'               Case "keyLast": SToLastRegister FlagCalendario
'               Case "keyNext": SToNextRegister FlagCalendario
'               Case "keyPrevious": SToPreviousRegister FlagCalendario
'               Case "keyFirst": SToFirstRegister FlagCalendario
'        End Select
'End Sub
'
'Private Sub txtCheque_Change()
'       lSave = False: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtCheque_GotFocus()
'        With txtCheque
'               .SelLength = .MaxLength
'               .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtCheque_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtObjeto.SetFocus
'End Sub
'
'Private Sub txtCheque_LostFocus()
'        txtCheque.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtDeposito_Change()
'       lSave = False: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtDeposito_GotFocus()
'        With txtDeposito
'               .SelLength = .MaxLength
'               .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtDeposito_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtValorPago.SetFocus
'End Sub
'
'Private Sub txtDeposito_LostFocus()
'        txtDeposito.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtDocumento_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtDocumento_GotFocus()
'        With txtDocumento
'               .SelLength = .MaxLength
'               .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtDocumento_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FFinancas("Documento") Then comTipo.SetFocus
'        End If
'End Sub
'
'Private Sub txtDocumento_LostFocus()
'        txtDocumento.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtIDFinancas_Change()
'           With CommandButtonOpcoes
'                   .Caption = IIf(FlagCPR, "Receber", "Pagar")
'                   .Enabled = Len(txtIDFinancas.Text) > 0
'           End With
'End Sub
'
'Private Sub txtAutomaticoGrade_Change()
'          With txtAutomaticoGrade
'                 If Trim(.Text) = vbNullString Then Exit Sub
'
'                If IsDate(CVDate(.Text)) Then
'                   Let DataAtual = CVDate(.Text)
'                   SGrades CVDate(.Text)
'                End If
'          End With
'End Sub
'
'Private Sub txtObjeto_Change()
'       lSave = False: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtObjeto_GotFocus()
'        With txtObjeto
'               .SelLength = .MaxLength
'               .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtObjeto_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If IniRegisterFieldLast Then SToSave
'        End If
'End Sub
'
'Private Sub txtObjeto_LostFocus()
'        txtObjeto.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtValor_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtValor_GotFocus()
'        With txtValor
'               .SelLength = .MaxLength
'               .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtValor_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FFinancas("Valor") Then actPrevisao.SetFocus
'        End If
'End Sub
'
'Private Sub txtValor_LostFocus()
'        txtValor.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtValorPago_Change()
'       lSave = False: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtValorPago_GotFocus()
'        With txtValorPago
'               .SelLength = .MaxLength
'               .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtValorPago_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FFinancas("ValorPago") Then actPagamento.SetFocus
'        End If
'End Sub
'
'Private Sub txtValorPago_LostFocus()
'        txtValorPago.BackColor = IniColorLostFocus
'End Sub
