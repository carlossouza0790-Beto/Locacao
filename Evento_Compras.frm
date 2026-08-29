VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "fm20.dll"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form EventoCompras 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Compras"
   ClientHeight    =   8340
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   19905
   Icon            =   "Evento_Compras.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   8340
   ScaleWidth      =   19905
   Begin VB.TextBox txtAutomatico 
      Height          =   495
      Left            =   -120
      TabIndex        =   46
      Text            =   "Text1"
      Top             =   1320
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Frame FrameCompras 
      Caption         =   "Finanças"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7095
      Index           =   1
      Left            =   5955
      TabIndex        =   24
      Top             =   840
      Visible         =   0   'False
      Width           =   11775
      Begin VB.TextBox txtObservacao 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1335
         Left            =   240
         MaxLength       =   255
         MultiLine       =   -1  'True
         TabIndex        =   37
         Top             =   5760
         Width           =   8175
      End
      Begin VB.Frame FrameCompras 
         Caption         =   "Impressos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2655
         Index           =   2
         Left            =   240
         TabIndex        =   34
         Top             =   2760
         Visible         =   0   'False
         Width           =   3735
         Begin VB.OptionButton OptionImpressos 
            Caption         =   "&Recibos"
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
            Index           =   1
            Left            =   960
            TabIndex        =   36
            Top             =   1560
            Width           =   2415
         End
         Begin VB.OptionButton OptionImpressos 
            Caption         =   "&Boleto Bancário"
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
            Left            =   960
            TabIndex        =   35
            Top             =   840
            Width           =   2415
         End
         Begin VB.Image ImageCompras 
            Height          =   480
            Index           =   2
            Left            =   240
            Picture         =   "Evento_Compras.frx":628A
            Top             =   1440
            Width           =   480
         End
         Begin VB.Image ImageCompras 
            Height          =   480
            Index           =   1
            Left            =   240
            Picture         =   "Evento_Compras.frx":6594
            Top             =   600
            Width           =   480
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridCheque 
         Height          =   2535
         Left            =   4080
         TabIndex        =   33
         Top             =   2880
         Visible         =   0   'False
         Width           =   7455
         _ExtentX        =   13150
         _ExtentY        =   4471
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   12582912
         ForeColorFixed  =   65535
         BackColorBkg    =   12632256
         FocusRect       =   2
         HighLight       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
      Begin VB.TextBox txtValorCompras 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   720
         Left            =   4080
         Locked          =   -1  'True
         TabIndex        =   30
         Text            =   "0,00"
         Top             =   720
         Width           =   4335
      End
      Begin VB.ComboBox comCondicoesPagamento 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   4080
         TabIndex        =   28
         Top             =   2280
         Visible         =   0   'False
         Width           =   4335
      End
      Begin VB.ComboBox comFormaPagamento 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   4080
         TabIndex        =   27
         Top             =   1680
         Width           =   4335
      End
      Begin VB.Label LabelCompras 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Observação:"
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
         Height          =   300
         Index           =   12
         Left            =   240
         TabIndex        =   38
         Top             =   5520
         Width           =   1515
      End
      Begin VB.Image ImageCompras 
         Height          =   1920
         Index           =   0
         Left            =   8520
         Picture         =   "Evento_Compras.frx":689E
         Stretch         =   -1  'True
         Top             =   480
         Width           =   2985
      End
      Begin MSForms.CommandButton CommandButtonOpcoes 
         Height          =   615
         Index           =   5
         Left            =   8520
         TabIndex        =   32
         ToolTipText     =   "Chamar a janela de pesquisa de consulta de produtos"
         Top             =   5760
         Width           =   3135
         Caption         =   "  Voltar [F12]"
         PicturePosition =   327683
         Size            =   "5530;1085"
         Picture         =   "Evento_Compras.frx":19DA0
         FontHeight      =   195
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
      End
      Begin MSForms.CommandButton CommandButtonOpcoes 
         Height          =   615
         Index           =   4
         Left            =   8520
         TabIndex        =   31
         ToolTipText     =   "Fecha o orçamento tornando-o em uma venda.  Carrega automaticamento o Financeiro."
         Top             =   6375
         Width           =   3135
         VariousPropertyBits=   25
         Caption         =   "   Concluir Venda [F7]"
         PicturePosition =   327683
         Size            =   "5530;1085"
         FontEffects     =   1073750016
         FontHeight      =   195
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
      End
      Begin VB.Label LabelCompras 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor:"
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
         Height          =   300
         Index           =   11
         Left            =   3240
         TabIndex        =   29
         Top             =   720
         Width           =   720
      End
      Begin VB.Label LabelCompras 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Condições de Pagamento:"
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
         Height          =   300
         Index           =   10
         Left            =   765
         TabIndex        =   26
         Top             =   2280
         Visible         =   0   'False
         Width           =   3165
      End
      Begin VB.Label LabelCompras 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Forma de Pagamento:"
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
         Height          =   300
         Index           =   3
         Left            =   1260
         TabIndex        =   25
         Top             =   1680
         Width           =   2670
      End
   End
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0080FF80&
      Height          =   255
      Left            =   960
      ScaleHeight     =   195
      ScaleWidth      =   1155
      TabIndex        =   21
      Top             =   1440
      Visible         =   0   'False
      Width           =   1215
   End
   Begin MSComctlLib.ListView ListViewCompras 
      Height          =   6975
      Left            =   -11640
      TabIndex        =   20
      Top             =   960
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   12303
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
   Begin VB.Frame FrameCompras 
      Height          =   7095
      Index           =   0
      Left            =   60
      TabIndex        =   3
      Top             =   840
      Width           =   11775
      Begin VB.Frame FrameCompras 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2175
         Index           =   3
         Left            =   8445
         TabIndex        =   39
         Top             =   2040
         Width           =   3255
         Begin VB.TextBox txtPesoCompras 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   12
            TabIndex        =   47
            Top             =   1800
            Width           =   3015
         End
         Begin VB.TextBox txtFormaDePagamento 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   105
            Locked          =   -1  'True
            MaxLength       =   12
            TabIndex        =   44
            Top             =   1200
            Width           =   3015
         End
         Begin VB.TextBox txtDesconto 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1440
            MaxLength       =   20
            TabIndex        =   41
            Top             =   240
            Width           =   1695
         End
         Begin VB.TextBox txtCoeficiente 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1440
            MaxLength       =   12
            TabIndex        =   40
            Top             =   600
            Width           =   1695
         End
         Begin VB.Label LabelCompras 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Peso do Orçamento:"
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
            Index           =   13
            Left            =   135
            TabIndex        =   48
            Top             =   1560
            Width           =   1845
         End
         Begin VB.Label LabelCompras 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Forma de Pagamento:"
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
            Left            =   120
            TabIndex        =   45
            Top             =   960
            Width           =   2010
         End
         Begin VB.Label LabelCompras 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Desconto [F2]:"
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
            Left            =   120
            TabIndex        =   43
            Top             =   240
            Width           =   1305
         End
         Begin VB.Label LabelCompras 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Coeficiente:"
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
            Left            =   375
            TabIndex        =   42
            Top             =   600
            Width           =   1050
         End
      End
      Begin rdActiveDate.ActiveDate actData 
         Height          =   315
         Left            =   840
         TabIndex        =   0
         Top             =   240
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
      Begin VB.CommandButton butBotoes 
         Height          =   600
         Index           =   0
         Left            =   10440
         Picture         =   "Evento_Compras.frx":1A0BA
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Calculadora para efetura calculos rapidos..."
         Top             =   240
         Width           =   600
      End
      Begin VB.CommandButton butBotoes 
         Height          =   600
         Index           =   1
         Left            =   11040
         Picture         =   "Evento_Compras.frx":1A3C4
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Emissão de Nota Fiscal..."
         Top             =   240
         Width           =   600
      End
      Begin VB.Frame FrameCompras 
         BackColor       =   &H00C0C0C0&
         Height          =   1095
         Index           =   4
         Left            =   8445
         TabIndex        =   7
         Top             =   840
         Width           =   3255
         Begin VB.Label LabelCompras 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Número do Orçamento"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   240
            Index           =   6
            Left            =   120
            TabIndex        =   12
            Top             =   120
            Width           =   3120
         End
         Begin VB.Label labelCodigo 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "00"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   29.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   615
            Left            =   120
            TabIndex        =   8
            Top             =   360
            Width           =   3015
         End
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         BackColor       =   &H0000C0C0&
         Height          =   300
         Left            =   8040
         Picture         =   "Evento_Compras.frx":1AC8E
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   240
         Width           =   375
      End
      Begin SimpleCombo.Combo comCliente 
         Height          =   315
         Left            =   3000
         TabIndex        =   1
         Top             =   240
         Width           =   5055
         _ExtentX        =   8916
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFDetalhes 
         Height          =   3855
         Left            =   120
         TabIndex        =   2
         Top             =   960
         Width           =   8295
         _ExtentX        =   14631
         _ExtentY        =   6800
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   4210752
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
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFFichaFinanceiro 
         Height          =   1815
         Left            =   120
         TabIndex        =   15
         Top             =   5160
         Width           =   8295
         _ExtentX        =   14631
         _ExtentY        =   3201
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   4210752
         BackColorBkg    =   14737632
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
      Begin VB.Label LabelCompras 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Data:"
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
         Left            =   240
         TabIndex        =   23
         Top             =   240
         Width           =   480
      End
      Begin MSForms.CommandButton CommandButtonOpcoes 
         Height          =   615
         Index           =   2
         Left            =   8520
         TabIndex        =   18
         ToolTipText     =   "Envia e-mail com o orçamento para o cliente."
         Top             =   6360
         Width           =   3135
         Caption         =   "  Enviar Orçamento [F11]"
         PicturePosition =   327683
         Size            =   "5530;1085"
         FontHeight      =   195
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
      End
      Begin MSForms.CommandButton CommandButtonOpcoes 
         Height          =   615
         Index           =   1
         Left            =   8520
         TabIndex        =   17
         ToolTipText     =   "Fecha o orçamento tornando-o em uma venda.  Carrega automaticamento o Financeiro."
         Top             =   5740
         Width           =   3135
         VariousPropertyBits=   25
         Caption         =   "   Fechar Orçamento [F9]"
         PicturePosition =   327683
         Size            =   "5530;1085"
         FontEffects     =   1073750016
         FontHeight      =   195
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
      End
      Begin MSForms.CommandButton CommandButtonOpcoes 
         Height          =   615
         Index           =   0
         Left            =   8520
         TabIndex        =   16
         ToolTipText     =   "Chamar a janela de pesquisa de consulta de produtos"
         Top             =   5120
         Width           =   3135
         Caption         =   "  Consultar Produtos [F3]"
         PicturePosition =   327683
         Size            =   "5530;1085"
         FontHeight      =   195
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
      End
      Begin VB.Label LabelCompras 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Últimos Pedidos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   435
         Index           =   8
         Left            =   120
         TabIndex        =   14
         Top             =   4800
         Width           =   8280
      End
      Begin VB.Label LabelCompras 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Itens"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   435
         Index           =   7
         Left            =   120
         TabIndex        =   13
         Top             =   600
         Width           =   8295
      End
      Begin VB.Label LabelCompras 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Total do Orçamento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   240
         Index           =   5
         Left            =   8445
         TabIndex        =   11
         Top             =   4320
         Width           =   1785
      End
      Begin VB.Label LabelCompras 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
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
         Left            =   2280
         TabIndex        =   5
         Top             =   240
         Width           =   660
      End
      Begin VB.Label LabelTotal 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H00008080&
         Height          =   495
         Left            =   8445
         TabIndex        =   4
         ToolTipText     =   "Valor total do Pedido"
         Top             =   4560
         Width           =   3255
      End
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   19
      Top             =   7965
      Width           =   19905
      _ExtentX        =   35110
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   8
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2469
            MinWidth        =   2469
            Picture         =   "Evento_Compras.frx":1AD78
            Text            =   "F4_Relatório"
            TextSave        =   "F4_Relatório"
            Object.ToolTipText     =   "Imprimir o Orçamento.  [F4]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Evento_Compras.frx":2099C
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nos Orçamento.  [F5]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2117
            MinWidth        =   2117
            Picture         =   "Evento_Compras.frx":217F0
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir um Orçamento.  [F6]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Evento_Compras.frx":2392C
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Orçamento.  [F7]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2293
            MinWidth        =   2293
            Picture         =   "Evento_Compras.frx":23D88
            Text            =   "F8_Novo"
            TextSave        =   "F8_Novo"
            Object.ToolTipText     =   "Limpar os campos para um novo Orçamento.  [F8]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":2A030
            Text            =   "F9_Fechar"
            TextSave        =   "F9_Fechar"
            Object.ToolTipText     =   "Fecha o Orçamento transformado em Venda e transferindo para o Financeiro"
         EndProperty
         BeginProperty Panel7 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":2FC54
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair do Orçamento.  [ESC]"
         EndProperty
         BeginProperty Panel8 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   2999
            MinWidth        =   2999
            Picture         =   "Evento_Compras.frx":300A8
            Object.ToolTipText     =   "Orçamento atual. / Quantidade de Orçamento."
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageListCompras 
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
         NumListImages   =   12
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":303C4
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":30818
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":30B34
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":30E50
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":312A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":36EC8
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":37D1C
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":39E58
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":3A2AC
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":40554
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":409A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Evento_Compras.frx":40DFC
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   22
      Top             =   0
      Width           =   19905
      _ExtentX        =   35110
      _ExtentY        =   1482
      ButtonWidth     =   1508
      ButtonHeight    =   1429
      Wrappable       =   0   'False
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImageListCompras"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   16
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Primeiro"
            Key             =   "keyFirst"
            Object.ToolTipText     =   "Navega para o primeiro Orçamento.  [Page Up]"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPrevious"
            Object.ToolTipText     =   "Navega para o Orçamento anterior.  [Home]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próximo"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para o próximo Orçamento.  [End]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Último"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para o último Orçamento.  [Page Down]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Relatório dos Orçamentos.  [F4]"
            ImageIndex      =   5
            Object.Width           =   1e-4
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nos Orçamentos.  [F5]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir um Orçamento.  [F6]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Orçamento.  [F7]"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para um novo Orçamento.   [F8]"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Grade"
            Key             =   "keyGrid"
            Object.ToolTipText     =   "Visualizar todos os Orçamento.   [F10]"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair dos Orçamentos.  [ESC}"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "EventoCompras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
''Tipo - Sim=Nota/Não=Sem Nota
'
'Option Explicit
''Private WithEvents poSendMail As vbSendMail.clsSendMail
'Dim rstClientes As New ADODB.Recordset
'Dim rstCompras As New ADODB.Recordset
'Dim rstComprasItens As New ADODB.Recordset
'Dim rstComprasBoleto As New ADODB.Recordset
'Dim rstProdutos As New ADODB.Recordset
'Dim rstTabelaFormaPagamento As New ADODB.Recordset
'Dim rstTabelaCondicoesPagamento As New ADODB.Recordset
'Dim rstGrid As New ADODB.Recordset
'Dim rstComprasFormaPagamento As New ADODB.Recordset
'Dim rstCheques As New ADODB.Recordset
'
'Dim SqlViewClientes As String
'Dim SqlViewCompras As String
'Dim SqlViewComprasItens As String
'Dim SqlViewComprasBoleto As String
'Dim SqlViewProdutos As String
'Dim SqlViewTabelaFormaPagamento As String
'Dim SqlViewTabelaCondicoesPagamento As String
'Dim SqlViewGrid As String
'Dim SqlViewFinanceiro As String
'Dim SqlViewCheques As String
'
'Dim aDiaFatura() As Integer
'
'Dim xValor As Currency, xQuantidade As Integer
'Dim xTotal As Currency, xDescontos As Currency
'
'Dim lSave As Boolean
'Dim LiComprasID As ListItem
'Dim VersionTheForm As String
'Dim FormSituacao As String
'
'Private Sub SToSearchNumber()
'          Dim Busca As String
'
'          Let Busca = InputBox("Informe o número do Orçamento que deseja localizar.", "Busca pelo Número do Orçamento.")
'          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
'              With rstCompras
'                     If .RecordCount > 0 Then .MoveFirst
'                     .Find "ID_Compras=" & Busca
'                     If Not .EOF Then
'                        SToLoad
'                     Else
'                         S_ErroBox "Nenhum Orçamento foi encontrado com o número pedido.", _
'                                       "Refaça a busca ou chame relatórios e verifique se existe o pedido que procura.", _
'                                       "Busca sem sucesso..."
'                     End If
'              End With
'         Else
'             S_ErroBox "Informação inadequada.", _
'                           "O que foi informado não é número de orçamento.", _
'                           "Busca cancelada..."
'         End If
'
'        S_EndOFMessage
'End Sub
'
'Private Function FCondicoesDePagamento(argCondicoesPagamento As Integer) As String
'          Dim CatalogDB As New ADOX.Catalog
'          Dim CmdDB As ADODB.Command
'          Dim rstCondicoesPagamento As New ADODB.Recordset
'          Dim Fld As ADODB.Field
'
'          If argCondicoesPagamento = 0 Then
'             FCondicoesDePagamento = "none"
'             Exit Function
'          End If
'
'           CatalogDB.ActiveConnection = CnnConexao
'           Set CmdDB = CatalogDB.Procedures("SPFaturamento_ReturnCondicoesDePagamento").Command
'                 CmdDB.Parameters("IDCondicoesPagamento") = argCondicoesPagamento
'           rstCondicoesPagamento.Open CmdDB, , adOpenForwardOnly, adLockReadOnly, adCmdStoredProc
'           With rstCondicoesPagamento
'                  If .RecordCount = 0 Then
'                     FCondicoesDePagamento = "none"
'                  Else
'                     FCondicoesDePagamento = IIf(IsNull(!Descricao), vbNullString, !Descricao)
'                  End If
'                  .Close
'                  Set rstCondicoesPagamento = Nothing
'            End With
'
'           Set CmdDB = Nothing
'           Set CatalogDB = Nothing
'End Function
'
'Private Function FHouvePagamento(argID As Integer) As Boolean
'          Dim SqlViewHouvePagamento As String
'          Dim rstHouvePagamento As New ADODB.Recordset
'
'          Let SqlViewHouvePagamento = "SELECT Count(Financeiro_Financas.DataVencimento) AS Total " & _
'                                                    "From Financeiro_Financas " & _
'                                                    "WHERE (((Financeiro_Financas.FlagStatus)=True) AND ((Financeiro_Financas.FlagOperacao)=True) AND ((Financeiro_Financas.FlagExclusao)=False))"
'          Set rstHouvePagamento = CreateObject("ADODB.RecordSet")
'          Set rstHouvePagamento.ActiveConnection = CnnConexao
'          rstHouvePagamento.Open SqlViewHouvePagamento, , adOpenKeyset, adCmdTable
'          FHouvePagamento = rstHouvePagamento!Total > 0
'          rstHouvePagamento.Close
'          Set rstHouvePagamento = Nothing
'End Function
'
'Private Function FTitulosPagos(argID As Integer) As String
'          Dim SqlViewTitulosPagos As String
'          Dim rstTitulosPagos As New ADODB.Recordset
'          Dim OsTitulosSao As String
'
'          Let SqlViewTitulosPagos = "SELECT Financeiro_Financas.ID_Compras, Financeiro_Financas.DataVencimento, Financeiro_Financas.TipoObjeto, Financeiro_Financas.FlagStatus " & _
'                                              "From Financeiro_Financas " & _
'                                              "WHERE (((Financeiro_Financas.ID_Compras)=" & argID & ") AND ((Financeiro_Financas.FlagStatus)=False))"
'          rstTitulosPagos.Open SqlViewTitulosPagos, , adOpenKeyset, adCmdTable
'          With rstTitulosPagos
'                 If .RecordCount = 0 Then Exit Function
'                 .MoveLast
'                 .MoveFirst
'                 Do While Not .EOF
'                             Let OsTitulosSao = OsTitulosSao & !TipoObjeto & ":" & CVDate(!DataVencimento) & " - "
'                             .MoveNext
'                 Loop
'          End With
'          rstTitulosPagos.Close
'          Set rstTitulosPagos = Nothing
'
'          FTitulosPagos = Trim(Left(OsTitulosSao, Len(OsTitulosSao) - 2))
'End Function
'
'Private Sub SDiasParaFaturar(argCondicao As String)
'          Dim CountBarra As Integer
'          Dim BarraContada As String
'          Dim CountValido As Integer
'
'          For CountBarra = 1 To Len(argCondicao)
'               If Mid$(argCondicao, CountBarra, 1) = "/" Then
'                  CountValido = CountValido + 1
'                  ReDim Preserve aDiaFatura(CountValido)
'                  aDiaFatura(CountValido) = CDbl(BarraContada)
'                  Let BarraContada = vbNullString
'               Else
'                   BarraContada = BarraContada & Mid$(argCondicao, CountBarra, 1)
'               End If
'          Next
'End Sub
'
'Private Sub STituloCheque()
'          With MSHFlexGridCheque
'                 .Clear
'                 .Rows = 2
'                 .Cols = 8
'
'                 .Row = 0
'                 .Col = 0: .Text = vbNullString: .ColWidth(0) = 0
'                 .Col = 1: .Text = "Banco": .ColWidth(1) = 900: .ColAlignment(1) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = RGB(177, 245, 12)
'                 .Col = 2: .Text = "Agência": .ColWidth(2) = 1000: .ColAlignment(2) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = RGB(177, 245, 12)
'                 .Col = 3: .Text = "Conta": .ColWidth(3) = 1000: .ColAlignment(3) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = RGB(177, 245, 12)
'                 .Col = 4: .Text = "Nº Cheque": .ColWidth(4) = 1200: .ColAlignment(4) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = RGB(177, 245, 12)
'                 .Col = 5: .Text = "Valor": .ColWidth(5) = 1000: .ColAlignment(5) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = RGB(177, 245, 12)
'                 .Col = 6: .Text = "Vencimento": .ColWidth(6) = 1400: .ColAlignment(6) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = RGB(177, 245, 12)
'                 .Col = 7: .Text = vbNullString: .ColWidth(7) = 800: .ColAlignment(7) = flexAlignLeftCenter: .CellFontBold = True: .CellForeColor = RGB(177, 245, 12)
'                 .Row = 1
'          End With
'End Sub
'
'Private Sub SVolta()
'          Dim CountMe As Integer
'
'          'Trocar titulo do ME
'          Me.Caption = VersionTheForm & " (Orçamento) Detalhe do orçamento..."
'
'          'Fechar os botões
'          For CountMe = 1 To ToolBarMenu.Buttons.Count - 1
'               ToolBarMenu.Buttons(CountMe).Enabled = True
'          Next
'          For CountMe = 1 To 5
'               StatusBarShotCut.Panels(CountMe).Enabled = True
'          Next
'
'          If FormSituacao <> "Consultando" Then
'             'Fechar o painel de fechamento
'             txtValorCompras.Text = "0,00"
'             comFormaPagamento.Text = vbNullString
'             comCondicoesPagamento.Text = vbNullString
'
'             'Limpar a grade
'             STituloCheque
'          End If
'          MSHFlexGridCheque.Visible = False
'          FrameCompras(1).Visible = False
'End Sub
'
'Private Sub SFecharCompras()
'          Dim CountMe As Integer
'
'          'Trocar titulo do ME
'          Me.Caption = VersionTheForm & " (Orçamento) Fechando o orçamento..."
'
'          'Fechar os botões
'          For CountMe = 1 To ToolBarMenu.Buttons.Count - 1
'               ToolBarMenu.Buttons(CountMe).Enabled = False
'          Next
'          ToolBarMenu.Buttons(11).Enabled = True
'          ToolBarMenu.Buttons(16).Enabled = True
'          For CountMe = 1 To 5
'               StatusBarShotCut.Panels(CountMe).Enabled = False
'          Next
'
'          'Acender painel de fechamento
'          txtValorCompras.Text = LabelTotal.Caption
'          With FrameCompras(1)
'                 .Height = 7095
'                 .Left = 60
'                 .Top = 840
'                 .Width = 11775
'                 .Visible = True
'          End With
'          comFormaPagamento.SetFocus
'End Sub
'
'Private Sub SCombo()
'          S_Message "Carregando clientes..."
'                        If F_ResearchTables("Cadastro_Clientes") Then
'                            With rstClientes
'                                   If .RecordCount > 0 Then
'                                      .MoveLast
'                                      .MoveFirst
'                                      comCliente.DataArray = .GetRows(.RecordCount)
'                                    Else
'                                        comCliente.DataArray = Empty
'                                    End If
'                                    .Close
'                                    Set rstClientes = Nothing
'                             End With
'                          End If
'
'       S_Message "Carregando Forma de Pagamento..."
'                        If F_ResearchTables("Tabela_FormaPagamento") Then
'                           With rstTabelaFormaPagamento
'                                  If .RecordCount > 0 Then
'                                     .MoveLast
'                                     .MoveFirst
'                                     Do While Not .EOF
'                                                 comFormaPagamento.AddItem IIf(IsNull(!Descricao), vbNullString, !Descricao)
'                                                 comFormaPagamento.ItemData(comFormaPagamento.NewIndex) = !ID_FormaPagamento
'
'                                                 .MoveNext
'                                     Loop
'                                     comFormaPagamento.Text = "DINHEIRO"
'                                  End If
'                                  .Close
'                                  Set rstTabelaFormaPagamento = Nothing
'                          End With
'                       End If
'
'       S_Message "Carregando Condições de Pagamento..."
'                        If F_ResearchTables("Tabela_CondicoesPagamento") Then
'                           With rstTabelaCondicoesPagamento
'                                  If .RecordCount > 0 Then
'                                     .MoveLast
'                                     .MoveFirst
'                                     Do While Not .EOF
'                                                 comCondicoesPagamento.AddItem IIf(IsNull(!Descricao), vbNullString, IIf(!Descricao = "0", "A VISTA", !Descricao))
'                                                 comCondicoesPagamento.ItemData(comCondicoesPagamento.NewIndex) = !ID_CondicoesPagamento
'
'                                                 .MoveNext
'                                     Loop
'                                  End If
'                                  .Close
'                                  Set rstTabelaCondicoesPagamento = Nothing
'                          End With
'                       End If
'
'        S_EndOFMessage
'End Sub
'
'Private Sub SExcluidoItemDoCompras()
'          Dim xExcluir As String
'
'          With MSHFDetalhes
'                .Col = 0: Let xExcluir = .Text
'                .Col = 1: Let xExcluir = xExcluir & " - " & .Text
'
'                If MsgBox(.Text & vbCrLf & "Deseja Realmente EXCLUIR este produto da Grade ?", _
'                   vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                   "Pedido de Exclusão") = vbNo Then GoTo GoSExcluidoItemDoCompras
'
'                S_Message "Excluindo produto da grade..."
'                               .Col = 0
'                               If Trim(.Text) <> vbNullString Then
'                                  If rstProdutos.RecordCount > 0 Then rstProdutos.MoveFirst
'                                  rstProdutos.Find "ID_Produto=" & .Text
'                                  If Not rstProdutos.EOF Then
'                                     If IniProductControl Then
'                                        .Col = 3
'                                         rstProdutos!EstoqueDisponivel = rstProdutos!EstoqueDisponivel + CDbl(.Text)
'                                         rstProdutos.Update
'                                     End If
'                                   End If
'                                End If
'                                .RemoveItem .Row
'                                .AddItem vbNullString
'          End With
'
'          SCalculoTotalNaGrade
'
'GoSExcluidoItemDoCompras:
'                        S_EndOFMessage
'End Sub
'
'Private Sub SWindowsProdutos()
'          pToSearchGenerality(1) = "Busca_Produto"
'          pToSearchGenerality(3) = "Produto"
'          pToSearchGenerality(4) = vbNullString
'          pToSearchGenerality(5) = "0"
'
'          pToSearchGenerality(2) = Me.Name
'
'          ToolsSearchSimples.Show
'End Sub
'
'Private Sub SListViewCompras_DblClick()
'        Dim Criterio As String
'
'        'on error Resume Next
'        Let Criterio = "ID_Compras=" & Trim(Mid((ListViewCompras.SelectedItem.Key), 4, Len(ListViewCompras.SelectedItem.Key) - 3))
'
'        With rstCompras
'               If .RecordCount > 0 Then .MoveFirst
'               .Find Criterio
'               If Not .EOF Then SToLoad
'        End With
'
'        ListViewCompras.Visible = False
'        comCliente.SetFocus
'End Sub
'
'Private Sub SToGrid()
'          SListViewCompras
'          With ListViewCompras
'                 .Visible = Not .Visible
'                 If .Visible Then
'                    .SetFocus
'                    SendKeys "{Down}"
'
'                    rstGrid.Close
'                    rstGrid.Open SqlViewGrid, , adOpenKeyset, adCmdTable
'                    SListViewCompras
'                 Else
'                     comCliente.SetFocus
'                 End If
'          End With
'End Sub
'
'Private Sub SToKeyPress()
'          Select Case LCase(Screen.ActiveControl.Name)
'                   Case "comcliente": CommandButtonTable.Value = True
'                   Case "mshfdetalhes": SWindowsProdutos
'          End Select
'End Sub
'
'Private Sub SListViewCompras()
'        Dim CountForBar As Long
'        Dim CountCores As Integer
'
'        ''on error GoTo err_SListViewCompras
'
'        S_Message "Cria o cabecalho..."
'                        With ListViewCompras
'                               .ColumnHeaders.Clear
'                               .ListItems.Clear
'                               .ColumnHeaders.Add , , "ID", 0
'                               .ColumnHeaders.Add , , "Orçamento", 1500, lvwColumnRight
'                               .ColumnHeaders.Add , , "Cliente", 2000, lvwColumnLeft
'                               .ColumnHeaders.Add , , "DDD", 1000, lvwColumnRight
'                               .ColumnHeaders.Add , , "Telefone", 2000, lvwColumnRight
'                               .ColumnHeaders.Add , , "DDD", 1000, lvwColumnRight
'                               .ColumnHeaders.Add , , "Telefone", 2000, lvwColumnRight
'                               .ColumnHeaders.Add , , "Valor", 2200, lvwColumnRight
'                               .ColumnHeaders.Add , , "Data", 800, lvwColumnCenter
'                        End With
'
'        S_Message "Carga de registro..."
'                       With rstGrid
'                              If .RecordCount > 0 Then .MoveLast: .MoveFirst
'                              Do While Not .EOF
'                                          Let CountForBar = CountForBar + 1
'                                          Set LiComprasID = ListViewCompras.ListItems.Add(, "ID" & Str(!ID_Compras), !ID_Compras)
'                                          LiComprasID.SubItems(1) = F_Zero(CStr(IIf(IsNull(!ID_Compras), 0, !ID_Compras)), 5)
'                                          LiComprasID.SubItems(2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
'                                          LiComprasID.SubItems(3) = IIf(IsNull(!DDD1), vbNullString, !DDD1)
'                                          LiComprasID.SubItems(4) = IIf(IsNull(!Telefone1), vbNullString, !Telefone1)
'                                          LiComprasID.SubItems(5) = IIf(IsNull(!DDD2), vbNullString, !DDD2)
'                                          LiComprasID.SubItems(6) = IIf(IsNull(!Telefone2), vbNullString, !Telefone2)
'                                          LiComprasID.SubItems(7) = Format(IIf(IsNull(!ValorTotal), vbNullString, !ValorTotal), cMaskCurrency)
'                                          LiComprasID.SubItems(8) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
'
'                                          .MoveNext
'                              Loop
'                              If .RecordCount > 0 Then .MoveFirst
'                      End With
'
'         S_Message "Configura cores"
'                         With PictureBg
'                                .BackColor = ListViewCompras.BackColor
'                                .ScaleMode = vbTwips
'                                .BorderStyle = vbBSNone
'                                .AutoRedraw = True
'                                .Visible = False
'
'                                .Top = ListViewCompras.Top
'                                .Left = ListViewCompras.Left
'                                .Width = ListViewCompras.Width
'                                .Height = ListViewCompras.ListItems(1).Height * (ListViewCompras.ListItems.Count)
'                                .ScaleHeight = ListViewCompras.ListItems.Count
'                                .ScaleWidth = 1
'                                .DrawWidth = 1
'                                .Cls
'
'                                For CountCores = 1 To ListViewCompras.ListItems.Count
'                                     If CountCores Mod 2 = 0 Then
'                                        PictureBg.Line (0, CountCores - 1)-(1, CountCores), RGB(199, 202, 208), BF
'                                     Else
'                                        PictureBg.Line (0, CountCores - 1)-(1, CountCores), RGB(255, 255, 255), BF
'                                     End If
'                                Next
'                         End With
'
'            ListViewCompras.Picture = PictureBg.Image
'            ListViewCompras.SetFocus
'
'err_SListViewCompras:
'                                S_EndOFMessage
'End Sub
'
'Private Sub SPosicionamento()
'          With rstCompras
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
'Private Sub SToExit()
'          Unload Me
'End Sub
'
'Private Sub SToEmail()
''          Dim LinhaDeDetalheDoProduto As String
''          Dim LinhaDeMaoDeObra As String
''          Dim bg As String
''
''           If labelCodigo.Caption = vbNullString Then GoTo GoSToEmail
''
''           Set poSendMail = New vbSendMail.clsSendMail
''
''           S_Message "Consistir paramêtros para internet "
''                            If Trim(IniParameterExitEmail) = vbNullString Then
''                               S_ErroBox "Não foi informado o SMTP para saída à internet...", _
''                                             "Vá a configuração do seu sistema e informe na aba parametros a saída para internet.", _
''                                             "Validação de Paramêtros..."
''                                GoTo GoSToEmail
''                            ElseIf Trim(IniParameterDoorEmail) = vbNullString Then
''                               S_ErroBox "Não foi informado a PORTA para saída à internet...", _
''                                             "Vá a configuração do seu sistema e informe na aba parametros a PORTA para internet.", _
''                                             "Validação de Paramêtros..."
''                                GoTo GoSToEmail
''                            End If
''
''           S_Message "Localiza o email do cliente"
''                           'existe cliente aberto
''                           If comCliente.id = 0 Then
''                              S_ErroBox "Não existe cliente aberto no orçamento...", _
''                                        "Escolha um orçamento que tenha cliente ou informe um cliente no orçamento atual...", _
''                                        "Validação de paramêtros"
''                              GoTo GoSToEmail
''                           End If
''
''                           'pega o email do cliente
''                           Dim rstEmailCliente As Recordset
''                           Dim EmailDoCliente As String
''                           Set rstEmailCliente = dbDatabase.OpenRecordset("Select Cadastro_Clientes.Email  " & _
''                                                                          "From Cadastro_Clientes " & _
''                                                                          "Where Cadastro_Clientes.ID_Cliente =" & comCliente.id)
''                           Let EmailDoCliente = IIf(IsNull(rstEmailCliente!Email), "sem email", rstEmailCliente!Email)
''                           If EmailDoCliente = "sem email" Then
''                              S_ErroBox "Não foi informado no cadastro de cliente o email", _
''                                        "Vá ao cadastro de cliente e na aba contato informe o e-mail que o cliente deseja receber mensagem", _
''                                        "Validação de paramêtros"
''                              GoTo GoSToEmail
''                           End If
''                           rstEmailCliente.Close
''                           Set rstEmailCliente = Nothing
''
''                           Rem criar o arquivo com o orçamento
''                           S_Message "Formando a cabelhado do pedido..."
''                                       Dim Body As String
''
''                                       Body = "<HTML>" & vbCrLf & vbCrLf
''                                       Body = Body & "<head>" & vbCrLf
''                                       Body = Body & "<title> ALFAMAR - ORÇAMENTO NUMERO " & labelCodigo.Caption & " </title>" & vbCrLf
''                                       Body = Body & "<STYLE>" & vbCrLf
''                                       Body = Body & "@media print { DIV.PAGEBREAK {page-break-before: always}}"
''                                       Body = Body & "</STYLE>" & vbCrLf
''                                       Body = Body & "</head>" & vbCrLf
''                                       Body = Body & "<body>" & vbCrLf
''                                       Body = Body & "<table align=center border=0 width='90%'>" & vbCrLf
''                                       Body = Body & "<tr><td width='10%' align=left valign=middle>" & vbCrLf
''                                       Body = Body & "<img src=logo.gif>" & vbCrLf
''                                       Body = Body & "</td><td align=left valign=middle>" & vbCrLf
''                                       Body = Body & "</td>" & vbCrLf
''                                       Body = Body & "<td align=right><font size=-1><b>Data: " & Format(Date, "dd/mm/yyyy") & "</font><b><BR><font size=-1><b>Hora: " & Format(Time, "hh:mm") & "h</b></font></td>" & vbCrLf
''                                       Body = Body & "</tr>" & vbCrLf
''                                       Body = Body & "</table><BR>" & vbCrLf
''
''                                       Body = Body & "<td align=left><font size=-1><b> Segue abaixo o orçamento conforme solicitado.   </font><b><BR><font size=-1></b></font></td>" & vbCrLf
''                                       Body = Body & "<td align=left><font size=-1><b> Contando com a habitual compreensão...  </font><b><BR><font size=-1></b></font></td>" & vbCrLf
''                                       Body = Body & "<td align=left><font size=-1><b> Wilson Lola  </font><b><BR><font size=-1></b></font></td>" & vbCrLf
''                                       Body = Body & "<td align=left><font size=-1><b> Gerente Administrativo  </font><b><BR><font size=-1></b></font></td>" & vbCrLf
''                                       Body = Body & "<td align=left><font size=-1><b> Alfamar - Mecânica e Auto Peças Ltda.  </font><b><BR><font size=-1></b></font></td>" & vbCrLf
''                                       Body = Body & "<td align=left><font size=-1><b> Fone 0XX 11 5011-6662 - 0XX 11 5011-1749 - 0XX 11 5011-9545 </font><b><BR><font size=-1></b></font></td>" & vbCrLf
''
''                                       Body = Body & "</tr>" & vbCrLf
''                                       Body = Body & "</table><BR>" & vbCrLf
''                                       Body = Body & "<table align=center width='90%' border=1 CELLPADDING=2 CELLSPACING=0>" & vbCrLf
''                                       Body = Body & "<tr bgcolor='" & gTableCorFundoCabecalho & "'>" & vbCrLf
''                                       Body = Body & " <th align=center><font color='" & gTableCorFonteCabecalho & "'> " & "ORÇAMENTO Nro. : " & labelCodigo.Caption & "</font></th>" & vbCrLf
''                                       Body = Body & "</tr>" & vbCrLf
''                                       Body = Body & "</table><BR>" & vbCrLf
''
''
''                                       Body = Body & "<table align=center width='90%' border=1 CELLPADDING=2 CELLSPACING=0>" & vbCrLf
''                                       Body = Body & "<tr bgcolor='" & gTableCorFundoCabecalho & "'>" & vbCrLf
''                                       Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'>" & "Nome do Cliente : " & comCliente.Text & "</font></th>" & vbCrLf
''                                       Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & "Placa do Veículo: " & comPlaca.Text & "</font></th>" & vbCrLf
''                                       Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & "Kilometragem    : " & IIf(Trim(txtKilometragem.Text) = vbNullString, "0", txtKilometragem.Text) & "</font></th>" & vbCrLf
''                                       Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & "Total do Pedido : R$ " & Format(IIf(Trim(labTotalGeral.Caption) = vbNullString, 0, labTotalGeral.Caption), cMaskCurrency) & "</font></th>" & vbCrLf
''                                       Body = Body & "</tr>" & vbCrLf
''                                       Body = Body & "<tr>" & vbCrLf
''
''                                S_Message "Formando o detalhe do pedido..."
''                                        Dim xContaDetalhe As Integer
''                                        Let xContaDetalhe = 0
''                                        Body = Body & "<table align=center width='90%' border=1 CELLPADDING=2 CELLSPACING=0>" & vbCrLf
''                                        Body = Body & "<tr bgcolor='" & gTableCorFundoCabecalho & "'>" & vbCrLf
''                                        Body = Body & "<BR><table width='90% align=center border='0'><TR><TD><B>Descriminação de Peças :</B></TD></TR>" & vbCrLf
''                                        Body = Body & "</tr>" & vbCrLf
''                                        Body = Body & "<tr>" & vbCrLf
''
''                                        Body = Body & "<table align=center width='90%' border=1 CELLPADDING=2 CELLSPACING=0>" & vbCrLf
''                                        Body = Body & "<tr bgcolor='" & gTableCorFundoCabecalho & "'>" & vbCrLf
''                                        Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'> CÓDIGO </font></th>" & vbCrLf
''                                        Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'> DESCRIÇÃO </font></th>" & vbCrLf
''                                        Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> QTDE </font></th>" & vbCrLf
''                                        Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> VALOR </font></th>" & vbCrLf
''                                        Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> DESCONTO </font></th>" & vbCrLf
''                                        Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> TOTAL </font></th>" & vbCrLf
''                                        Body = Body & "</tr>" & vbCrLf
''                                        Body = Body & "<tr>" & vbCrLf
''
''                               S_Message "Loop de carga do pedido..."
''                                        For xContaDetalhe = 1 To MSHFDetalhes.Rows - 1
''                                            MSHFDetalhes.Row = xContaDetalhe
''                                            MSHFDetalhes.Col = 1
''                                            If Trim(MSHFDetalhes.Text) <> vbNullString Then
''                                               MSHFDetalhes.Col = 1
''                                               If Trim(MSHFDetalhes.Text) <> vbNullString Then Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'>" & MSHFDetalhes.Text & " </font></th>" & vbCrLf
''                                               MSHFDetalhes.Col = 2
''                                               If Trim(MSHFDetalhes.Text) <> vbNullString Then Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'>" & MSHFDetalhes.Text & " </font></th>" & vbCrLf
''                                               MSHFDetalhes.Col = 3
''                                               If Trim(MSHFDetalhes.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFDetalhes.Text & " </font></th>" & vbCrLf
''                                               MSHFDetalhes.Col = 4
''                                               If Trim(MSHFDetalhes.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFDetalhes.Text & " </font></th>" & vbCrLf
''                                               MSHFDetalhes.Col = 5
''                                               If Trim(MSHFDetalhes.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFDetalhes.Text & " </font></th>" & vbCrLf
''                                               MSHFDetalhes.Col = 6
''                                               If Trim(MSHFDetalhes.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFDetalhes.Text & " </font></th>" & vbCrLf
''                                               Body = Body & "</tr>" & vbCrLf
''                                            End If
''                                        Next
''
''                        S_Message "Formando a mão de obra..."
''                                    Dim xContaMao As Integer
''                                    Let xContaMao = 0
''                                    Body = Body & "<table align=center width='90%' border=1 CELLPADDING=2 CELLSPACING=0>" & vbCrLf
''                                    Body = Body & "<tr bgcolor='" & gTableCorFundoCabecalho & "'>" & vbCrLf
''                                    Body = Body & "<BR><table width='90% align=center border='0'><TR><TD><B>Descriminação da Mão de Obra - Serviços(s) Prestado(s) :</B></TD></TR>" & vbCrLf
''                                    Body = Body & "</tr>" & vbCrLf
''                                    Body = Body & "<tr>" & vbCrLf
''
''
''                                    Body = Body & "<table align=center width='90%' border=1 CELLPADDING=2 CELLSPACING=0>" & vbCrLf
''                                    Body = Body & "<tr bgcolor='" & gTableCorFundoCabecalho & "'>" & vbCrLf
''                                    Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'> CÓDIGO </font></th>" & vbCrLf
''                                    Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'> DESCRIÇÃO </font></th>" & vbCrLf
''                                    Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> VALOR </font></th>" & vbCrLf
''                                    Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> DESCONTO </font></th>" & vbCrLf
''                                    Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'> TOTAL </font></th>" & vbCrLf
''                                    Body = Body & "</tr>" & vbCrLf
''                                    Body = Body & "<tr>" & vbCrLf
''                                    For xContaMao = 1 To MSHFMao.Rows - 1
''                                        MSHFMao.Row = xContaMao
''                                        MSHFMao.Col = 1
''                                        If Trim(MSHFMao.Text) <> vbNullString Then
''                                           MSHFMao.Col = 1
''                                           If Trim(MSHFMao.Text) <> vbNullString Then Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'>" & MSHFMao.Text & " </font></th>" & vbCrLf
''                                           MSHFMao.Col = 2
''                                           If Trim(MSHFMao.Text) <> vbNullString Then Body = Body & " <th align=left><font color='" & gTableCorFonteCabecalho & "'>" & MSHFMao.Text & " </font></th>" & vbCrLf
''                                           MSHFMao.Col = 3
''                                           If Trim(MSHFMao.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFMao.Text & " </font></th>" & vbCrLf
''                                           MSHFMao.Col = 4
''                                           If Trim(MSHFMao.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFMao.Text & " </font></th>" & vbCrLf
''                                           MSHFMao.Col = 5
''                                           If Trim(MSHFMao.Text) <> vbNullString Then Body = Body & " <th align=right><font color='" & gTableCorFonteCabecalho & "'>" & MSHFMao.Text & " </font></th>" & vbCrLf
''                                           Body = Body & "</tr>" & vbCrLf
''                                        End If
''                                    Next
''
''                           Body = Body & "<BR><BR>" & vbCrLf
''                           Body = Body & "</body>" & vbCrLf
''                           Body = Body & "</HTML>" & vbCrLf
''
''                           'setando biblioteca para envio
''                           S_Message "Abrindo portas para envio..."
''                                    poSendMail.Recipient = LCase(EmailDoCliente)
''                                    poSendMail.AsHTML = True
''                                    poSendMail.SMTPHostValidation = VALIDATE_HOST_NONE
''                                    poSendMail.UseAuthentication = True
''                                    poSendMail.SMTPHost = IniParameterExitEmail '"smtp.sao.terra.com.br" ' IniParameterExitEmail    'ex.:  "smtp.sao.terra.com.br"
''                                    poSendMail.SMTPPort = IniParameterDoorEmail
''                                    poSendMail.From = "alfamarfiat@terra.com.br"
''                                    poSendMail.Subject = "Orçamento - Nro.: " & labelCodigo.Caption
''                                    poSendMail.UserName = IniParameterUserName
''                                    poSendMail.Password = F_DecryptText(IniParameterPassWordEmail, "password") '"50119545"
''                                    poSendMail.Message = Body
''                                    poSendMail.EncodeType = MIME_ENCODE
''                                    poSendMail.Send
''
''                           'fechando envio
''                           Set poSendMail = Nothing
''
''                           MsgBox "E-mail enviado com sucesso...", vbExclamation, "Processo de envio confirmado..."
''
''GoSToEmail:
'             S_EndOFMessage
'End Sub
'
'Private Sub SToLoad()
'           If IniToEnvironmentTratamentoDeErros Then
'              'on error GoTo 0
'           Else
'               'on error GoTo errGoSToLoad
'           End If
'
'          Dim xValor
'          Dim xQuantidade
'          Dim xDesconto
'          Dim xTotal
'
'         SToNew
'
'         Let FormSituacao = "Consultando"
'         S_Message "Cabeça do pedido..."
'                         With rstCompras
'                                labelCodigo.Caption = !ID_Compras
'                                If Not IsNull(!DataCadastro) Then actData.Text = !DataCadastro
'                                If Not IsNull(!ID_Cliente) Then comCliente.ID = !ID_Cliente
'                                If Not IsNull(!Desconto) Then txtDesconto.Text = !Desconto
'                                If Not IsNull(!Coeficiente) Then txtCoeficiente.Text = !Coeficiente
'                                If Not IsNull(!FormaPagamento) Then txtFormaDePagamento.Text = !FormaPagamento
'                                If Not IsNull(!ValorTotal) Then LabelTotal.Caption = !ValorTotal
'                                If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
'                                If Not IsNull(!FormaPagamento) Then comFormaPagamento.Text = !FormaPagamento
'                                If Not IsNull(!CondicoesPagamento) Then comCondicoesPagamento.Text = !CondicoesPagamento
'                                If Not IsNull(!TransportadoraPesoBruto) Then txtPesoCompras.Text = !TransportadoraPesoBruto
'                                FlagTipoCustomer = !Tipo
'                         End With
'
'          S_Message "Produtos do pedido"
'                          S_Message "Estabelecendo consulta para o produtos"
'                                          Dim rstConsultandoDetalhes As New ADODB.Recordset
'                                          rstConsultandoDetalhes.Open "SELECT * From Evento_ComprasItens " & _
'                                                                                  "WHERE (((Evento_ComprasItens.ID_Compras)=" & labelCodigo.Caption & _
'                                                                                  ") AND ((Evento_ComprasItens.FlagExclusao)=False))", , adOpenKeyset, adCmdTable
'                                          With rstConsultandoDetalhes
'                                                 If .RecordCount > 0 Then
'                                                    .MoveFirst
'                                                    Let pLinhaGrade = 0
'                                                    Do While Not .EOF
'                                                                Let pLinhaGrade = pLinhaGrade + 1
'                                                                If (MSHFDetalhes.Rows - 1) <= pLinhaGrade Then MSHFDetalhes.AddItem vbNullString
'                                                                If rstProdutos.RecordCount > 0 Then rstProdutos.MoveFirst
'                                                                rstProdutos.Find "ID_Produto=" & !ID_Produto
'                                                                If Not rstProdutos.EOF Then
'                                                                   MSHFDetalhes.TextMatrix(pLinhaGrade, 0) = rstProdutos!ID_Produto
'                                                                   MSHFDetalhes.TextMatrix(pLinhaGrade, 1) = IIf(IsNull(rstProdutos!Codigo), vbNullString, rstProdutos!Codigo)
'                                                                   MSHFDetalhes.TextMatrix(pLinhaGrade, 2) = IIf(IsNull(rstProdutos!Descricao), vbNullString, rstProdutos!Descricao)
'                                                               End If
'                                                               MSHFDetalhes.TextMatrix(pLinhaGrade, 3) = Format(IIf(IsNull(!ValorLista), 0, !ValorLista), cMaskCurrency)
'                                                               MSHFDetalhes.TextMatrix(pLinhaGrade, 4) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
'                                                               MSHFDetalhes.TextMatrix(pLinhaGrade, 5) = IIf(IsNull(!Quantidade), 1, !Quantidade)
'                                                               MSHFDetalhes.TextMatrix(pLinhaGrade, 6) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
'                                                               LabelTotal.Caption = Format(LabelTotal.Caption + !ValorTotal, cMaskCurrency)
'
'                                                                .MoveNext
'                                                   Loop
'                                                   .Close
'                                                   Set rstConsultandoDetalhes = Nothing
'
'                                                   S_FlexColor &H8000000E, &HE0E0E0, MSHFDetalhes
'                                                   S_EndOFMessage
'                                                End If
'                                         End With
'        SCalculoTotalNaGrade
'
'        S_Message "Carregando forma de pagamento do orçamento"
'                    Dim CatalogDB As New ADOX.Catalog
'                    Dim CmdDB As ADODB.Command
'                    Dim rstComprasFormaPagamento As New ADODB.Recordset
'                    Dim Fld As ADODB.Field
'
'                   CatalogDB.ActiveConnection = CnnConexao
'                   Set CmdDB = CatalogDB.Procedures("SPReturn_ComprasFormaPagamento").Command
'                                     CmdDB.Parameters("IDCompras") = labelCodigo.Caption
'                   rstComprasFormaPagamento.Open CmdDB, , adOpenForwardOnly, adLockReadOnly, adCmdStoredProc
'                   With rstComprasFormaPagamento
'                          If .RecordCount > 0 Then
'                              MSHFlexGridCheque.Visible = True
'                              Do While Not .EOF
'                                            MSHFlexGridCheque.TextMatrix(MSHFlexGridCheque.Rows - 1, 1) = IIf(IsNull(!BancoCliente), vbNullString, !BancoCliente)
'                                            MSHFlexGridCheque.TextMatrix(MSHFlexGridCheque.Rows - 1, 2) = IIf(IsNull(!Agencia), vbNullString, !Agencia)
'                                            MSHFlexGridCheque.TextMatrix(MSHFlexGridCheque.Rows - 1, 3) = IIf(IsNull(!NroConta), vbNullString, !NroConta)
'                                            MSHFlexGridCheque.TextMatrix(MSHFlexGridCheque.Rows - 1, 4) = IIf(IsNull(!NroCheque), vbNullString, !NroCheque)
'                                            MSHFlexGridCheque.TextMatrix(MSHFlexGridCheque.Rows - 1, 5) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
'                                            MSHFlexGridCheque.TextMatrix(MSHFlexGridCheque.Rows - 1, 6) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
'                                            If Not IsNull(!DataVencimento) Then MSHFlexGridCheque.TextMatrix(MSHFlexGridCheque.Rows - 1, 7) = F_Week(!DataVencimento, True)
'                                            MSHFlexGridCheque.AddItem vbNullString
'
'                                            .MoveNext
'                              Loop
'                          End If
'                   End With
'
'        S_Message "Verificando se houve pagamento de algum titulo"
'                        MSHFDetalhes.Enabled = FHouvePagamento(rstCompras!ID_Compras)
'                        CommandButtonOpcoes(1).Enabled = FHouvePagamento(rstCompras!ID_Compras)
'
'         S_EndOFMessage
'         Exit Sub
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
'Private Function FCompras(aFields As String) As Boolean
'        Dim Flag As Boolean
'        Let Flag = True
'
'        Select Case aFields
'               Case "Desconto"
'                      If Trim(txtDesconto.Text) <> vbNullString Then
'                         txtCoeficiente.Text = F_Coeficiente(Trim(txtDesconto.Text) & "+")
'                      End If
'               Case "Cliente"
'                    If comCliente.ID = 0 Then
'                       S_ErroBox "Sem Cliente...", _
'                                 "Não foi escolhido nenhum Cliente para fazer o pedido...", _
'                                 "Validação de campos..."
'                       Let Flag = False
'                    End If
'        End Select
'
'        If Not Flag Then
'           Select Case aFields
'                  Case "Desconto": txtDesconto.SetFocus
'                  Case "Cliente": comCliente.SetFocus
'           End Select
'        End If
'
'        FCompras = Flag
'End Function
'
'Private Sub SLastLine(aGrade As MSHFlexGrid)
'        Dim ContaLinha As Integer
'
'        Let ContaLinha = 0
'        aGrade.SetFocus
'        For ContaLinha = 1 To aGrade.Rows - 1
'            SendKeys "{DOWN}", True
'        Next
'End Sub
'
'Private Sub SToReport()
'          Dim WhatReport As String
'
'          S_Message "Verificando existencia da estrutura do relatório"
'                          WhatReport = IniPathStructureReport & "Eve_Compras.rpt"
'                          If Dir(WhatReport) = vbNullString Then
'                             S_ErroBox "Arquivo de estrutura...", _
'                                           "Não foi localizado o arquivo de Estrutura do relatório no caminho: " & IniPathStructureReport, _
'                                           "Validação de relatório"
'                             S_EndOFMessage
'                             Exit Sub
'                          End If
'
'             S_Message "Existe pedido ativo"
'                            If Val(labelCodigo.Caption) = 0 Then
'                               If Trim(labelCodigo.Tag) = vbNullString Then
'                                  S_ErroBox "Sem Pedido...", _
'                                                "Nenhum pedido foi escolhido para impressão.  Escolha um pedido.", _
'                                                "Sem pedido para impressão."
'                                  Exit Sub
'                               Else
'                                  labelCodigo.Caption = labelCodigo.Tag
'                                  labelCodigo.Tag = vbNullString
'                               End If
'                            End If
'
'            S_Message "Procura o  Relatório..."
'                            Set pCrystalReport = pCrystalApplication.OpenReport(WhatReport)
'
'            S_Message "Parametros redefinidos pelo sistema..."
'                            S_ImpPreview
'
'            S_Message "Carregando View do Relatório..."
'                           pCrystalReport.FormulaFields.GetItemByName("DataExtensa").Text = "'" & F_DateExtenso(Date) & "'" 'coloca o nome da empresa
'                           pCrystalReport.FormulaFields.GetItemByName("Propaganda").Text = "'" & IniReportParameterMarketing & "'"
'                           pCrystalReport.RecordSelectionFormula = "{Evento_Compras.ID_Compras}=" & labelCodigo.Caption & _
'                                                                                   " and {Evento_Compras.FlagExclusao}=False"
'
'           S_Message "Localizando base de dados para relatório..."
'                          For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
'                               pCrystalDatabaseTable.Location = IniPathDataBase
'                          Next
'
'                          Set pCrystalSubReport = pCrystalReport.OpenSubreport("Sub_ComprasProdutos.rpt")
'                          'pCrystalSubReport.RecordSelectionFormula = " not {Evento_ComprasItens.FlagExclusao}"
'                          For Each pCrystalDatabaseTable In pCrystalSubReport.Database.Tables
'                               pCrystalDatabaseTable.Location = IniPathDataBase
'                          Next
'
'                          Set pCrystalSubReport = pCrystalReport.OpenSubreport("SubEve_ComprasVencimentos.rpt")
'                          pCrystalSubReport.RecordSelectionFormula = "not {Evento_ComprasFormaPagamento.FlagExclusao}"
'                          For Each pCrystalDatabaseTable In pCrystalSubReport.Database.Tables
'                               pCrystalDatabaseTable.Location = IniPathDataBase
'                          Next
'
'           ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
'           ToolsIimpression.CRViewerRelatorios.ViewReport
'
'           S_EndOFMessage
'End Sub
'
'Private Sub SToSearch()
'          pToSearchGenerality(1) = "Evento_Compras"
'          pToSearchGenerality(2) = Me.Name
'          pToSearchGenerality(3) = "Yes"
'
'          ToolsSearch.Show
'
'          S_EndOFMessage
'End Sub
'
'Private Sub SToLastRegister()
'           If F_MoveRegister(rstCompras, MOVE_LAST, Me) Then SToLoad
'          SToLoad
'End Sub
'
'Private Sub SToNextRegister()
'           If F_MoveRegister(rstCompras, MOVE_NEXT, Me) Then SToLoad
'          SToLoad
'End Sub
'
'Private Sub SToPreviousRegister()
'           If F_MoveRegister(rstCompras, MOVE_PREVIOUS, Me) Then SToLoad
'          SToLoad
'End Sub
'
'Private Sub SToFirstRegister()
'           If F_MoveRegister(rstCompras, MOVE_FIRST, Me) Then SToLoad
'          SToLoad
'End Sub
'
'Private Sub STituloProduto()
'        S_Message "Configurando grade de Produtos..."
'                        With MSHFDetalhes
'                               .Clear
'                               .Rows = 2
'                               .Cols = 8
'
'                               .Row = 0
'                               .Col = 0
'                               .ColWidth(0) = 0: MSHFDetalhes.CellFontBold = True
'                               .CellForeColor = &HFFFF&
'
'                               .Col = 1: .Text = "Código": .ColWidth(1) = 1160: .CellFontBold = True: .CellForeColor = &HFFFF&
'                               .Col = 2: .Text = "Descrição": .ColWidth(2) = 3000: .CellFontBold = True: .CellForeColor = &HFFFF&
'                               .Col = 3: .Text = "Lista.": .ColWidth(3) = 900: .CellFontBold = True: .CellForeColor = &HFFFF&
'                               .Col = 4: .Text = "Unit.": .ColWidth(4) = 900:  .ColAlignment(4) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
'                               .Col = 5: .Text = "Qtde.": .ColWidth(5) = 900:  .ColAlignment(5) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
'                               .Col = 6: .Text = "Total": .ColWidth(6) = 1200:  .ColAlignment(6) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
'                               .Col = 7: .Text = "": .ColWidth(7) = 800
'                         End With
'
'        S_EndOFMessage
'End Sub
'
'Private Sub STituloFichaFinanceira()
'        S_Message "Configurando grade da Ficha Financeira..."
'                        With MSHFFichaFinanceiro
'                               .Clear
'                               .Rows = 2
'                               .Cols = 5
'
'                               .Row = 0
'                               .Col = 0
'                               .ColWidth(0) = 0: .CellFontBold = True: .CellForeColor = &HFFFF&
'                               .Col = 1: .Text = "Pedido": .ColWidth(1) = 1000: .CellFontBold = True: .CellForeColor = &HFFFF&
'                               .Col = 2: .Text = "Data": .ColWidth(2) = 1100: .CellFontBold = True: .CellForeColor = &HFFFF&
'                               .Col = 3: .Text = "Valor": .ColWidth(3) = 1500: .CellFontBold = True: .CellForeColor = &HFFFF&
'                               .Col = 4: .Text = "Situação": .ColWidth(4) = 4580: .ColAlignment(4) = flexAlignLeftCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
'                         End With
'
'         S_EndOFMessage
'End Sub
'
'Private Sub actData_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub actData_GotFocus()
'          actData.SelLength = Len(actData.Text)
'          actData.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub actData_KeyPress(KeyAscii As Integer)
'          If KeyAscii = vbKeyReturn Then comCliente.SetFocus
'End Sub
'
'Private Sub actData_LostFocus()
'          actData.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub butBotoes_Click(Index As Integer)
'        Select Case Index
'                 Case 0: ToolsCalculadora.Show
'                 Case 1: SCalculoTotalNaGrade
'        End Select
'End Sub
'
'Private Sub comCliente_LostFocus()
'          'Base de Calculo
'          txtDesconto.Text = IIf(IsNull(comCliente.Column(2)), 0, comCliente.Column(2))
'          txtCoeficiente.Text = IIf(IsNull(comCliente.Column(3)), 1, comCliente.Column(3))
'          txtFormaDePagamento.Text = FCondicoesDePagamento(IIf(IsNull(comCliente.Column(4)), 0, comCliente.Column(4)))
'
'          'Chamar os últimos pedidos
'          If comCliente.ID > 0 Then
'            Dim rstúltimosPedidos As New ADODB.Recordset
'            Dim CountúltimosPedidos As Integer
'
'            Set rstúltimosPedidos = CreateObject("ADODB.RecordSet")
'            Set rstúltimosPedidos.ActiveConnection = CnnConexao
'            rstúltimosPedidos.Open "Select Evento_Compras.ID_Compras, Evento_Compras.DataCadastro, Evento_Compras.ValorTotal " & _
'                                            "From Evento_Compras Where (((Evento_Compras.ID_Cliente)=" & comCliente.ID & _
'                                            ") and ((Evento_Compras.FlagExclusao)=False)) Order By Evento_Compras.DataCadastro Desc", _
'                                            CnnConexao, adOpenKeyset, adCmdTable
'            With rstúltimosPedidos
'                   If .RecordCount <> 0 Then
'                      Do While Not .EOF
'                                   Let CountúltimosPedidos = CountúltimosPedidos + 1
'                                   MSHFFichaFinanceiro.AddItem vbNullString
'                                   MSHFFichaFinanceiro.Row = CountúltimosPedidos
'                                   MSHFFichaFinanceiro.Col = 1: MSHFFichaFinanceiro.Text = F_Zero(CStr(!ID_Compras), 5)
'                                   MSHFFichaFinanceiro.Col = 2: MSHFFichaFinanceiro.Text = !DataCadastro
'                                   MSHFFichaFinanceiro.Col = 3: MSHFFichaFinanceiro.Text = Format(!ValorTotal, cMaskCurrency)
'                                   MSHFFichaFinanceiro.Col = 4: MSHFFichaFinanceiro.Text = FTitulosPagos(!ID_Compras)
'                                   .MoveNext
'                      Loop
'                   End If
'                   .Close
'                   Set rstúltimosPedidos = Nothing
'            End With
'          End If
'End Sub
'
'Private Sub comCondicoesPagamento_GotFocus()
'          With comCondicoesPagamento
'                 If Trim(.Text) = vbNullString Then .Text = IIf(Trim(txtFormaDePagamento.Text) = vbNullString, "A Vista", txtFormaDePagamento.Text)
'                 .SelLength = Len(.Text)
'                 .BackColor = IniColorGoFocus
'          End With
'End Sub
'
'Private Sub comCondicoesPagamento_KeyPress(KeyAscii As Integer)
'          Dim NovoValor As Currency
'          Dim CountVezes As Integer
'          Dim ADataE As Date
'
'          With MSHFlexGridCheque
'                If KeyAscii = vbKeyReturn Then
'                   If comFormaPagamento.Text = "CHEQUE" Then
'                      .Row = 1
'                      ' Condicionado valor
'                      If comCondicoesPagamento.Text = "A VISTA" Then
'                         .Col = 5: .Text = txtValorCompras.Text
'                         .Col = 6: .Text = Format(Date, cMaskDateFour)
'                         .Col = 1: .SetFocus
'                      Else
'                         'Trazer os dias e quantidade
'                         STituloCheque
'                         SDiasParaFaturar comCondicoesPagamento.Text & "/"
'                         Let NovoValor = Round(CDbl(txtValorCompras.Text) / UBound(aDiaFatura), 2)
'                         For CountVezes = 1 To UBound(aDiaFatura)
'                              .Row = CountVezes
'                              If CountVezes = 1 Then
'                                 If (NovoValor * UBound(aDiaFatura)) <> CDbl(txtValorCompras.Text) Then
'                                    .Col = 5: .Text = Format(NovoValor + CDbl(txtValorCompras.Text) - (NovoValor * UBound(aDiaFatura)), cMaskCurrency)
'                                 Else
'                                     .Col = 5: .Text = Format(NovoValor, cMaskCurrency)
'                                 End If
'                              Else
'                                  .Col = 5: .Text = Format(NovoValor, cMaskCurrency)
'                              End If
'
'                              ' Validar a data pelo Feriado
'                              ADataE = (Date + aDiaFatura(CountVezes))
'                              Do While True
'                                           If Is_Holidays(CVDate(ADataE)) Then
'                                                If IniHolidayAfter Then
'                                                   ADataE = F_NewDate(ADataE, "+")
'                                                ElseIf IniHolidayBefore Then
'                                                        ADataE = F_NewDate(ADataE, "-")
'                                                ElseIf IniHolidayToAccept Then
'                                                       Exit Do
'                                                End If
'                                          ElseIf Is_EndOFWeek(ADataE) Then
'                                                If IniHolidayAfter Then
'                                                   ADataE = F_NewDate(ADataE, "+")
'                                                ElseIf IniHolidayBefore Then
'                                                        ADataE = F_NewDate(ADataE, "-")
'                                                ElseIf IniHolidayToAccept Then
'                                                       Exit Do
'                                                End If
'                                           Else
'                                               Exit Do
'                                           End If
'                                Loop
'                              .Col = 6: .Text = Format(ADataE, cMaskDateFour)
'                              .Col = 7: .Text = F_Week(ADataE, IniToShowExtenseDate)
'                              .AddItem vbNullString
'                         Next
'                         S_FlexColor &HE0E0E0, &H80000005, MSHFlexGridCheque
'                         SLastLine MSHFlexGridCheque
'
'                         .Row = 1
'                         .Col = 1
'                         .SetFocus
'                      End If
'                   End If
'                End If
'          End With
'End Sub
'
'Private Sub comCondicoesPagamento_LostFocus()
'          comCondicoesPagamento.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub comFormaPagamento_GotFocus()
'          With comFormaPagamento
'                 .SelLength = Len(.Text)
'                 .BackColor = IniColorGoFocus
'
'                 LabelCompras(10).Visible = IIf(FormSituacao = "Incluido", False, True)
'                 comCondicoesPagamento.Visible = IIf(FormSituacao = "Incluido", False, True)
'                 MSHFlexGridCheque.Visible = IIf(FormSituacao = "Incluido", False, True)
'          End With
'End Sub
'
'Private Sub comFormaPagamento_KeyPress(KeyAscii As Integer)
'          CommandButtonOpcoes(4).Enabled = Len(comFormaPagamento.Text) > 0
'
'          If KeyAscii = vbKeyReturn Then
'            LabelCompras(10).Visible = IIf(UCase(comFormaPagamento.Text) = "CHEQUE", True, False)
'            comCondicoesPagamento.Visible = IIf(UCase(comFormaPagamento.Text) = "CHEQUE", True, False)
'            MSHFlexGridCheque.Visible = IIf(UCase(comFormaPagamento.Text) = "CHEQUE", True, False)
'
'            If comFormaPagamento.Text = "CHEQUE" Then
'               comCondicoesPagamento.SetFocus
'            Else
'               CommandButtonOpcoes(4).SetFocus
'            End If
'          Else
'             If KeyAscii < 32 Or KeyAscii > 127 Then Exit Sub
'             F_ComboAutoComplete comFormaPagamento, KeyAscii
'             KeyAscii = 0
'         End If
'End Sub
'
'Private Sub comFormaPagamento_LostFocus()
'          comFormaPagamento.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub CommandButtonOpcoes_Click(Index As Integer)
'          Select Case Index
'                   Case 0: SWindowsProdutos
'                   Case 1: SFecharCompras
'                   Case 2
'                   Case 4: SToSave True
'                   Case 5: SVolta
'          End Select
'End Sub
'
'Private Sub CommandButtonTable_Click()
'        pToSearchGenerality(1) = "Busca_Clientes"
'        pToSearchGenerality(3) = "Clientes"
'        pToSearchGenerality(4) = vbNullString
'        pToSearchGenerality(5) = "0"
'
'        pToSearchGenerality(2) = Me.Name
'
'        ToolsSearchSimples.Show
'End Sub
'
'Private Sub comCliente_GotFocus()
'        lSave = True: S_Buttom "IO", lSave, Me
'       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
'End Sub
'
'Private Sub comCliente_KeyPress(KeyAscii As Integer)
'        'on error Resume Next
'
'        If KeyAscii = vbKeyReturn Then
'           If FCompras("Cliente") Then
'              MSHFDetalhes.Row = 1
'              MSHFDetalhes.Col = 1
'              MSHFDetalhes.SetFocus
'           End If
'        End If
'End Sub
'
'Private Sub comPlaca_GotFocus()
'       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
'End Sub
'
'Private Sub SToExclude()
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToExclude
'        End If
'
'        If Trim(labelCodigo.Caption) = vbNullString Or labelCodigo.Caption = "00" Then
'           S_ErroBox "Sem número carregado.", _
'                         "Não foi carregado nenhum orçamento.  Efetue a carga do orçamento que deseja excluir", _
'                         "Pedido de Exclusão"
'           Exit Sub
'        End If
'
'        If MsgBox("Deseja realmente EXCLUIR o Orçamento de Número " & labelCodigo.Caption, _
'                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                      "Pedido de Exclusão...") = vbNo Then Exit Sub
'
'        'Excluindo detalhes
'        CnnConexao.Execute ("Update Evento_ComprasItens " & _
'                                     "Set Evento_ComprasItens.FlagExclusao=True" & _
'                                     ",Evento_ComprasItens.LoginExclusao='" & pUsuarioLogado & _
'                                     "', Evento_ComprasItens.DataExclusao=#" & Format(Date, cMaskDateSql) & _
'                                     "#, Evento_ComprasItens.HoraExclusao=#" & Time & _
'                                     "# Where Evento_ComprasItens.ID_Compras=" & labelCodigo.Caption)
'
'        'Excluindo Compras
'        CnnConexao.Execute ("Update Evento_Compras " & _
'                                     "Set Evento_Compras.FlagExclusao=True" & _
'                                     ",Evento_Compras.LoginExclusao='" & pUsuarioLogado & _
'                                     "', Evento_Compras.DataExclusao=#" & Format(Date, cMaskDateSql) & _
'                                     "#, Evento_Compras.HoraExclusao=#" & Time & _
'                                     "# Where Evento_Compras.ID_Compras=" & labelCodigo.Caption)
'
'        'Excluindo forma de pagamento do Compras
'        CnnConexao.Execute ("Update Evento_ComprasFormaPagamento " & _
'                                     "Set Evento_ComprasFormaPagamento.FlagExclusao=True" & _
'                                     ",Evento_ComprasFormaPagamento.LoginExclusao='" & pUsuarioLogado & _
'                                     "', Evento_ComprasFormaPagamento.DataExclusao=#" & Format(Date, cMaskDateSql) & _
'                                     "#, Evento_ComprasFormaPagamento.HoraExclusao=#" & Time & _
'                                     "# Where Evento_ComprasFormaPagamento.ID_Compras=" & labelCodigo.Caption)
'
''        MsgBox "A T E N Ç Ã O:" & vbNewLine & vbNewLine & _
''                   "FOI EXCLUIDO O ORÇAMENTO NRO: " & F_Zero(labelCodigo.Caption, 6) & vbNewLine & _
''                   "A FORMA DE PAGAMENTO CONSTA NO FINANCEIRO." & vbNewLine & vbNewLine & _
''                   "A EXCLUSÃO NO FINANCEIRO DEVE SER FEITA PELO MÓDULO DO FINANCEIRO " & vbNewLine & _
''                   "AFIM DE MANTER SEUS SALDOS.", vbExclamation, "Exclusão de Orçamento."
'
'        SToNew
'        MsgBox "Exclusão Concluida...", vbExclamation, "Confirmação de Exclusão."
'
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToExclude:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToExclude", Me.Name)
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
'Private Sub SToSave(argFlag As Boolean)
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToSave
'        End If
'
'         Dim IDCompras As Integer
'         Dim xContaDetalhe As Integer
'         Dim xQuantidade As Integer
'
'        With rstCompras
'               If Trim(labelCodigo.Caption) = vbNullString Or labelCodigo.Caption = "00" Then
'                  .AddNew
'               Else
'                   If .RecordCount > 0 Then .MoveFirst
'                   .Find "ID_Compras=" & labelCodigo.Caption
'                   If Not rstCompras.EOF Then
'                      If MsgBox("Orçamento já gravado.  Deseja Alterar ?", _
'                                    vbYesNo + vbInformation + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                                    "Pedido de Gravação/Alteração") = vbNo Then GoTo GoSToSave
'                   Else
'                       .AddNew
'                   End If
'               End If
'
'               ' gravar o pedido
'               S_Message "Gravando o cabeçalho do pedido..."
'                               !ID_Cliente = comCliente.ID
'                               !Desconto = IIf(Trim(txtDesconto.Text) = vbNullString, 0, txtDesconto.Text)
'                               !Coeficiente = CDbl(IIf(Trim(txtCoeficiente.Text) = vbNullString, 1, txtCoeficiente.Text))
'                               !ValorTotal = CDbl(IIf(Trim(LabelTotal.Caption) = vbNullString, 0, LabelTotal.Caption))
'                               !Tipo = FlagTipoCustomer
'                               !FormaPagamento = IIf(Trim(comFormaPagamento.Text) = vbNullString, Null, comFormaPagamento.Text)
'                               !CondicoesPagamento = IIf(Trim(comCondicoesPagamento.Text) = vbNullString, Null, comCondicoesPagamento.Text)
'                               !ValorTotal = CDbl(txtValorCompras.Text)
'                               !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
'                               !TransportadoraPesoBruto = IIf(Trim(txtPesoCompras.Text) = vbNullString, Null, txtPesoCompras.Text)
'                               If IsNull(!DataCadastro) Then !DataCadastro = Date
'                               .Update
'                               IDCompras = !ID_Compras
'        End With
'
'        ' Atualizado estoque
'        If IniProductControl Then
'        End If
'
'        ' Excluido o pedido anterior.
'        S_Message "Exclui o pedido antigo..."
'                        CnnConexao.Execute "Update Evento_ComprasItens Set FlagExclusao=True Where ID_Compras=" & IDCompras
'
'        S_Message "Gravando o detalhe do pedido..."
'                        With MSHFDetalhes
'                               Let xContaDetalhe = 0
'                               For xContaDetalhe = 1 To .Rows - 1
'                                    If Trim(.TextMatrix(xContaDetalhe, 1)) <> vbNullString Then
'                                         rstComprasItens.AddNew
'                                         rstComprasItens!ID_Compras = IDCompras
'                                         If Trim(.TextMatrix(xContaDetalhe, 0)) <> vbNullString Then rstComprasItens!ID_Produto = .TextMatrix(xContaDetalhe, 0)
'                                         If Trim(.TextMatrix(xContaDetalhe, 3)) <> vbNullString Then rstComprasItens!ValorLista = CDbl(.TextMatrix(xContaDetalhe, 3))
'                                         If Trim(.TextMatrix(xContaDetalhe, 4)) <> vbNullString Then rstComprasItens!ValorUnitario = CDbl(.TextMatrix(xContaDetalhe, 4))
'                                         If Trim(.TextMatrix(xContaDetalhe, 5)) <> vbNullString Then rstComprasItens!Quantidade = .TextMatrix(xContaDetalhe, 5)
'                                         If Trim(.TextMatrix(xContaDetalhe, 6)) <> vbNullString Then rstComprasItens!ValorTotal = CDbl(.TextMatrix(xContaDetalhe, 6))
'                                         rstComprasItens.Update
'                                    End If
'                               Next
'                        End With
'
'
'           If Not argFlag Then GoTo GoSToSave
'
'           Rem *** ATUALIZAR A FORMA DE PAGAMENTO QUE CLIENTE ESCOLHEU **********************************************
'           'Apagando lançamento já feito no finaneiro
'           CnnConexao.Execute ("Update Evento_ComprasFormaPagamento " & _
'                                        "Set Evento_ComprasFormaPagamento.FlagExclusao=True, " & _
'                                        "Evento_ComprasFormaPagamento.LoginExclusao='" & pUsuarioLogado & _
'                                        "',Evento_ComprasFormaPagamento.DataExclusao=#" & Format(Date, cMaskDateSql) & _
'                                        "#, Evento_ComprasFormaPagamento.HoraExclusao=#" & Time & "#" & _
'                                        " Where Evento_ComprasFormaPagamento.ID_Compras=" & IDCompras)
'
'           'Abrindo a Forma de Pagamento do Orçamento
'           Let SqlViewFinanceiro = "Select * From Evento_ComprasFormaPagamento where ((Evento_ComprasFormaPagamento.FlagExclusao)=False)"
'           Set rstComprasFormaPagamento = CreateObject("ADODB.RecordSet")
'           Set rstComprasFormaPagamento.ActiveConnection = CnnConexao
'           rstComprasFormaPagamento.Open SqlViewFinanceiro, , adOpenKeyset, adCmdTable
'
'           S_Message "Transferência para o financeiro"
'                           Select Case LCase(comFormaPagamento.Text)
'                                     Case "dinheiro"
'                                             With rstComprasFormaPagamento
'                                                   .AddNew
'                                                   !ID_Compras = IDCompras
'                                                   !DataPagamento = Date
'                                                   !DataCadastro = Date
'                                                   !Valor = CDbl(txtValorCompras.Text)
'                                                   .Update
'                                             End With
'                                     Case "cheque"
'                                            S_Message "Gravando os cheques..."
'                                                            With MSHFlexGridCheque
'                                                                   Let xContaDetalhe = 0
'                                                                   For xContaDetalhe = 1 To .Rows - 1
'                                                                        If Trim(.TextMatrix(xContaDetalhe, 5)) <> vbNullString Then
'                                                                           rstComprasFormaPagamento.AddNew
'                                                                           rstComprasFormaPagamento!ID_Compras = IDCompras
'                                                                           rstComprasFormaPagamento!DataCadastro = Format(Date, cMaskDateFour)
'                                                                           rstComprasFormaPagamento!Valor = CDbl(.TextMatrix(xContaDetalhe, 5))
'                                                                           rstComprasFormaPagamento!DataVencimento = .TextMatrix(xContaDetalhe, 6)
'                                                                           rstComprasFormaPagamento.Update
'                                                                        End If
'                                                                   Next
'                                                              End With
'                                                              rstComprasFormaPagamento.Close
'                                                              Set rstComprasFormaPagamento = Nothing
'                                    Case Else
'                                           S_ErroBox "Forma de pagamento não cadastrado.", _
'                                                         "Não existe a forma informada no cadastro.  Solicite a adição do pelo seu suporte.", _
'                                                         "Validação de dados"
'                           End Select
'
'
''           Rem *** ATUALIZAR O FINANCEIRO E CONTROLE DE CHEQUE **********************************************
''           'Apagando lançamento já feito no finaneiro
''           CnnConexao.Execute ("Update Financeiro_Financas " & _
''                                        "Set Financeiro_Financas.FlagExclusao=False, " & _
''                                        "Financeiro_Financas.LoginExclusao='" & pUsuarioLogado & _
''                                        "',Financeiro_Financas.DataExclusao=#" & Format(Date, cMaskDateSql) & _
''                                        "#, Financeiro_Financas.HoraExclusao=#" & Time & "#" & _
''                                        " Where Financeiro_Financas.ID_Compras=" & IDCompras)
''
''           'Abrindo o financeiro
''           Let SqlViewFinanceiro = "Select * From Financeiro_Financas where ((Financeiro_Financas.FlagExclusao)=False)"
''           Set rstFinanceiro = CreateObject("ADODB.RecordSet")
''           Set rstFinanceiro.ActiveConnection = CnnConexao
''           rstFinanceiro.Open SqlViewFinanceiro, , adOpenKeyset, adCmdTable
''
''           S_Message "Transferência para o financeiro"
''                           Select Case LCase(comFormaPagamento.Text)
''                                     Case "dinheiro"
''                                             With rstFinanceiro
''                                                   .AddNew
''                                                   !ID_Compras = IDCompras
''                                                   !ID_Estabelecimento = comCliente.id
''                                                   !Documento = "Orçamento/Pedido Nro: " & IDCompras
''                                                   !DataCadastro = Date
''                                                   !Valor = CDbl(txtValorCompras.Text)
''                                                   !DataPrevisao = MSHFlexGridCheque.Text
''                                                   !DataVencimento = MSHFlexGridCheque.Text
''                                                   !DataPagamento = Date
''                                                   !ValorPago = CDbl(txtValorCompras.Text)
''
''                                                   .Update
''                                             End With
''                                     Case "cheque"
''                                            S_Message "Gravando os cheques..."
''                                                            With MSHFlexGridCheque
''                                                                   Let xContaDetalhe = 0
''                                                                   For xContaDetalhe = 1 To .Rows - 1
''                                                                        .Row = xContaDetalhe
''                                                                        .Col = 5
''                                                                        If Trim(.Text) <> vbNullString Then
''                                                                           rstFinanceiro.AddNew
''                                                                           rstFinanceiro!ID_Compras = IDCompras
''                                                                           rstFinanceiro!ID_Estabelecimento = comCliente.id
''                                                                           rstFinanceiro!Documento = "Orçamento/Pedido Nro: " & F_Zero(CStr(IDCompras), 5)
''                                                                           rstFinanceiro!Tipo = "AND"
''                                                                           rstFinanceiro!DataCadastro = Format(Date, cMaskDateFour)
''                                                                           .Col = 5: rstFinanceiro!Valor = CDbl(.Text)
''                                                                           .Col = 6: rstFinanceiro!DataPrevisao = Format(.Text, cMaskDateFour)
''                                                                                        rstFinanceiro!DataVencimento = Format(.Text, cMaskDateFour)
''                                                                           rstFinanceiro!FlagOperacao = True
''                                                                           rstFinanceiro.Update
''                                                                        End If
''                                                                   Next
''                                                              End With
''                                                              rstFinanceiro.Close
''                                                              Set rstFinanceiro = Nothing
''
''                                              S_Message "Atualizando controle de cheques"
''                                                              'Abrindo o controle de cheque
''                                                              Let SqlViewCheques = "Select * From Financeiro_ControleCheques Where ((Financeiro_ControleCheques.FlagExclusao)=False)"
''                                                              rstCheques.Open SqlViewCheques, , adOpenKeyset, adCmdTable
''
''                                                              With MSHFlexGridCheque
''                                                                     Let xContaDetalhe = 0
''                                                                     For xContaDetalhe = 1 To .Rows - 1
''                                                                          .Row = xContaDetalhe
''                                                                          .Col = 5
''                                                                          If Trim(.Text) <> vbNullString Then
''                                                                             rstCheques.AddNew
''                                                                             rstCheques!QuemPassou = comCliente.Text
''                                                                             rstCheques!Titulo = "Orçamento/Pedido Nro: " & F_Zero(CStr(IDCompras), 5)
''                                                                             .Col = 1: rstCheques!BancoCliente = IIf(Trim(.Text) = vbNullString, Null, .Text)
''                                                                             .Col = 2: rstCheques!Agencia = IIf(Trim(.Text) = vbNullString, Null, .Text)
''                                                                             .Col = 3: rstCheques!NroConta = IIf(Trim(.Text) = vbNullString, Null, .Text)
''                                                                             .Col = 4: rstCheques!NroCheque = IIf(Trim(.Text) = vbNullString, Null, .Text)
''                                                                             .Col = 5: rstCheques!Valor = CDbl(.Text)
''                                                                             .Col = 6: rstCheques!Data = Format(.Text, cMaskDateFour)
''                                                                             If IsNull(rstCheques!DataCadastro) Then rstCheques!DataCadastro = Date
''                                                                              rstCheques.Update
''                                                                           End If
''                                                                      Next
''                                                                 End With
''
''                                                                 rstCheques.Close
''                                                                 Set rstCheques = Nothing
''                           End Select
'                           FrameCompras(1).Visible = False
'                           labelCodigo.Tag = labelCodigo.Caption
'
'GoSToSave:
'        SVolta
'        SToNew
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
'Private Sub SMarcarCelularAtiva(Coluna As Integer, Linha As Integer, Grade As MSHFlexGrid)
'        Dim Forloop As Integer
'        Dim SimNao As Boolean
'        Dim CorAUsar
'        Let SimNao = True
'
'        Let CorAUsar = IIf(F_EImpar(Linha), &HE0E0E0, &H80000005)
'        For Forloop = 0 To Grade.Cols - 1
'            Grade.Col = Forloop
'            Grade.CellBackColor = CorAUsar
'        Next
'        Grade.Col = Coluna: Grade.CellBackColor = RGB(255, 255, 0)
'End Sub
'
'Private Sub SMarcarLinhaAtiva(argRow As Integer, Grade As MSHFlexGrid)
'        Dim ForCols As Integer
'
'        Grade.Row = argRow
'        For ForCols = 0 To Grade.Cols - 1
'            Grade.Col = ForCols
'            Grade.CellBackColor = RGB(199, 202, 208)
'        Next
'        Grade.Col = 1
'        Grade.SetFocus
'End Sub
'
'Private Function F_BuscaNasGrades(Codigo As String)
'        Dim LinhaAtualGrade As Integer
'        Dim LinhaAtual As Integer
'        Dim ColunaAtual As Integer
'
'        With MSHFDetalhes
'               Let LinhaAtual = .Row
'               Let ColunaAtual = .Col
'
'               If LinhaAtual > 1 Then
'                  Let LinhaAtualGrade = 1
'                  .Col = 1
'                  Let pContadorLoop = 0
'                  For pContadorLoop = LinhaAtualGrade To .Rows - LinhaAtual
'                       .Row = pContadorLoop
'                       If .Text = Codigo Then F_BuscaNasGrades = .Row: Exit Function
'                  Next
'                  F_BuscaNasGrades = 0
'               End If
'
'               Let .Row = LinhaAtual
'               Let .Col = ColunaAtual
'        End With
'End Function
'
'Private Sub SToNew()
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToNew
'        End If
'
'        S_Message "Nova entrada de dados..."
'                        actData.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
'                        comCliente.ID = 0
'                        txtDesconto.Text = vbNullString
'                        txtCoeficiente.Text = vbNullString
'                        txtFormaDePagamento.Tag = vbNullString
'                        txtFormaDePagamento.Text = vbNullString
'                        txtPesoCompras.Text = vbNullString
'
'        S_Message " Limpa as grades de Visualização"
'                        STituloProduto
'                        STituloFichaFinanceira
'
'        S_Message " Limpa os valores dos totais"
'                        labelCodigo.Caption = "00"
'                        LabelTotal.Caption = "0,00"
'
'        S_Message "Coloca foco no cliente"
'                        Let FormSituacao = "Incluido"
'                        comCliente.SetFocus
'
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
'Private Sub SCalculoTotalNaGrade()
'          Dim zValor As Currency
'          Dim zQuantidade As Currency
'
'          LabelTotal.Caption = "0,00"
'
'          Let pContadorLoop = 0
'          With MSHFDetalhes
'                 For pContadorLoop = 1 To .Rows - 1
'                      If Trim(.TextMatrix(pContadorLoop, 1)) = vbNullString Then Exit For
'                      zValor = CDbl(.TextMatrix(pContadorLoop, 4))
'                      zQuantidade = CDbl(.TextMatrix(pContadorLoop, 5))
'                      .TextMatrix(pContadorLoop, 6) = Format(zValor * zQuantidade, cMaskCurrency)
'
'                      LabelTotal.Caption = Format(CDbl(LabelTotal.Caption) + CDbl(.TextMatrix(pContadorLoop, 6)), cMaskCurrency)
'                 Next
'            End With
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
'               Case vbKeyF2: txtDesconto.SetFocus
'               Case vbKeyF3: SToKeyPress
'               Case vbKeyF4: SToReport
'               Case vbKeyF5
'                       If Shift = 1 Then
'                          If StatusBarShotCut.Panels(1).Enabled Then SToSearchNumber
'                       Else
'                          If StatusBarShotCut.Panels(1).Enabled Then SToSearch
'                       End If
'               Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
'               Case vbKeyF7
'                       If StatusBarShotCut.Panels(6).Enabled Then SToSave True
'                       If StatusBarShotCut.Panels(3).Enabled Then SToSave False
'               Case vbKeyF8
'                       If IniToShowGridMain Then ListViewCompras.Visible = False
'                       If StatusBarShotCut.Panels(4).Enabled Then SToNew
'               Case vbKeyF9: SFecharCompras
'               Case vbKeyF10: If IniToShowGridMain And rstCompras.RecordCount > 0 Then SToGrid
'               Case vbKeyF12: If FrameCompras(1).Visible Then SVolta
'               Case vbKeyHome: If Shift = 1 Then SToNextRegister
'               Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
'               Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
'               Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
'               Case vbKeyEscape: SToExit
'        End Select
'End Sub
'
'Private Sub Form_Load()
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoForm_Load
'        End If
'
'        Let VersionTheForm = "V1.0.1"
'        Let FormSituacao = "Incluido"
'        S_Message "Iniciando Janela de Orçamento (Item)"
'                        S_CentralizaWin HBSLoc, Me, 800
'                        If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'                        Me.ScaleMode = vbTwips
'                        Me.Caption = VersionTheForm & "(Orçamento) Detalhe do orçamento..."
'                        Show
'
'        S_Message "Verificando se existe arquivo..."
'                        If Not F_ResearchTables("Cadastro_Clientes") Then GoTo GoForm_Load
'                        If Not F_ResearchTables("Evento_Compras") Then GoTo GoForm_Load
'                        If Not F_ResearchTables("Evento_ComprasItens") Then GoTo GoForm_Load
'                        If Not F_ResearchTables("Evento_ComprasFormaPagamento") Then GoTo GoForm_Load
'                        If Not F_ResearchTables("Cadastro_Produtos") Then GoTo GoForm_Load
'                        If Not F_ResearchTables("Tabela_CondicoesPagamento") Then GoTo GoForm_Load
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, F_ResearchTables("Evento_Compras")
'
'        S_Message "Estabelecendo conexão com o servidor de dados..."
'                        Let SqlViewClientes = "Select Cadastro_Clientes.ID_Cliente, Cadastro_Clientes.Fantasia, Cadastro_Clientes.Desconto, Cadastro_Clientes.Coeficiente, Cadastro_Clientes.ID_CondicoesPagamento " & _
'                                                     "From Cadastro_Clientes " & _
'                                                     "Where ((Cadastro_Clientes.FlagExclusao)=False) Order By Cadastro_Clientes.Fantasia"
'                        Let SqlViewCompras = "Select * From Evento_Compras Where ((Evento_Compras.FlagExclusao)=False)"
'                        Let SqlViewComprasItens = "Select * From Evento_ComprasItens Where ((Evento_ComprasItens.FlagExclusao)=False)"
'                        Let SqlViewProdutos = "Select * From Cadastro_Produtos Where ((Cadastro_Produtos.FlagExclusao)=False) Order By Cadastro_Produtos.Descricao"
'                        Let SqlViewTabelaFormaPagamento = "Select * From Tabela_FormaPagamento Where ((Tabela_FormaPagamento.FlagExclusao)=False)"
'                        Let SqlViewTabelaCondicoesPagamento = "Select * From Tabela_CondicoesPagamento Where ((Tabela_CondicoesPagamento.FlagExclusao)=False)"
'                        Let SqlViewGrid = "Select Evento_Compras.ID_Compras, Cadastro_Clientes.Fantasia, Cadastro_Clientes.DDD1, Cadastro_Clientes.Telefone1, Cadastro_Clientes.DDD2, Cadastro_Clientes.Telefone2, Evento_Compras.ValorTotal, Evento_Compras.DataCadastro " & _
'                                                "From Evento_Compras Inner Join Cadastro_Clientes ON Evento_Compras.ID_Cliente=Cadastro_Clientes.ID_Cliente " & _
'                                                "where ((Evento_Compras.FlagExclusao)=False)"
'
'        S_Message "Abrindo tabela de clientes..."
'                       Set rstClientes = CreateObject("ADODB.RecordSet")
'                       Set rstClientes.ActiveConnection = CnnConexao
'                       rstClientes.Open SqlViewClientes, , adOpenKeyset, adCmdTable
'        S_Message "Abrindo tabela de Orçamento..."
'                       Set rstCompras = CreateObject("ADODB.RecordSet")
'                       Set rstCompras.ActiveConnection = CnnConexao
'                       rstCompras.Open SqlViewCompras, , adOpenKeyset, adCmdTable
'        S_Message "Abrindo tabela de Itens de Orçamentos..."
'                       Set rstComprasItens = CreateObject("ADODB.RecordSet")
'                       Set rstComprasItens.ActiveConnection = CnnConexao
'                       rstComprasItens.Open SqlViewComprasItens, , adOpenKeyset, adCmdTable
'        S_Message "Abrindo tabela de Produtos..."
'                       Set rstProdutos = CreateObject("ADODB.RecordSet")
'                       Set rstProdutos.ActiveConnection = CnnConexao
'                       rstProdutos.Open SqlViewProdutos, , adOpenKeyset, adCmdTable
'        S_Message "Abrindo tabela de Forma de Pagamento..."
'                       Set rstTabelaFormaPagamento = CreateObject("ADODB.RecordSet")
'                       Set rstTabelaFormaPagamento.ActiveConnection = CnnConexao
'                       rstTabelaFormaPagamento.Open SqlViewTabelaFormaPagamento, , adOpenKeyset, adCmdTable
'        S_Message "Abrindo tabela de Condições de Pagamento..."
'                       Set rstTabelaCondicoesPagamento = CreateObject("ADODB.RecordSet")
'                       Set rstTabelaCondicoesPagamento.ActiveConnection = CnnConexao
'                       rstTabelaCondicoesPagamento.Open SqlViewTabelaCondicoesPagamento, , adOpenKeyset, adCmdTable
'        S_Message "Abrindo tabela da Grade..."
'                       Set rstGrid = CreateObject("ADODB.RecordSet")
'                       Set rstGrid.ActiveConnection = CnnConexao
'                       rstGrid.Open SqlViewGrid, , adOpenKeyset, adCmdTable
'
'        S_Message "Configuraçao local..."
'                        If IniRegisterSuportShortcutKey Then
'                           If Not StatusBarShotCut.Visible Then Me.Height = Me.Height + StatusBarShotCut.Height
'                        Else
'                            Me.Height = Me.Height - StatusBarShotCut.Height
'                        End If
'                        StatusBarShotCut.Visible = IniToShowShortcutKeyboardKeys
'                        S_ShotCutKey IniToShowShortcutKeyboardKeys, rstCompras.AbsolutePosition, rstCompras.RecordCount, Me
'                        CommandButtonOpcoes(0).Enabled = IniToShowButtonEmail
'                        Let lSave = False: S_Buttom "IO", lSave, Me
'                        actData.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
'                        ToolBarMenu.Buttons(15).Visible = IniToShowGridMain
'
'        S_Message "Carregar grade"
'                   If IniToShowGridMain And rstCompras.RecordCount > 0 Then
'                      With ListViewCompras
'                            .Left = FrameCompras(0).Left: .Top = 840: .Width = FrameCompras(0).Width
'                      End With
'                      SListViewCompras
'                   End If
'
'        S_Message "Carregando combo..."
'                       SCombo
'
'        S_Message "Montar grade de operação..."
'                        STituloProduto
'                        STituloFichaFinanceira
'                        STituloCheque
'
'        S_Message "Posicionamento de registro..."
'                        SPosicionamento
'
'        S_EndOFMessage
'        Exit Sub
'
'GoForm_Load:
'           S_ErroBox "Tabela não existe...", "A tabela Cliente não existe no banco de dados atual...", "Verificação de Tabelas..."
'
'errGoForm_Load:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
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
'Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'          'on error Resume Next
'
'          If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
'
'          rstCompras.Close
'          rstComprasItens.Close
'          rstProdutos.Close
'          rstTabelaCondicoesPagamento.Close
'          rstGrid.Close
'
'          Set rstCompras = Nothing
'          Set rstComprasItens = Nothing
'          Set rstProdutos = Nothing
'          Set rstTabelaCondicoesPagamento = Nothing
'          Set rstGrid = Nothing
'End Sub
'
'Private Sub labelCodigo_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub LabelTotal_Change()
'          CommandButtonOpcoes(1).Enabled = CDbl(LabelTotal.Caption) > 0
'          StatusBarShotCut.Panels(6).Enabled = CDbl(LabelTotal.Caption) > 0
'End Sub
'
'Private Sub ListViewCompras_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
'          S_SortKeyListView ListViewCompras, ColumnHeader.Index - 1
'End Sub
'
'Private Sub ListViewCompras_DblClick()
'          SListViewCompras_DblClick
'End Sub
'
'Private Sub ListViewCompras_KeyPress(KeyAscii As Integer)
'         If KeyAscii = vbKeyReturn Then SListViewCompras_DblClick
'End Sub
'
'Private Sub MSHFDetalhes_Click()
'        SMarcarCelularAtiva MSHFDetalhes.Col, MSHFDetalhes.Row, MSHFDetalhes
'End Sub
'
'Private Sub MSHFDetalhes_DblClick()
'          SExcluidoItemDoCompras
'End Sub
'
'Private Sub MSHFDetalhes_KeyPress(KeyAscii As Integer)
'            ''on error GoTo errMshfDetalhesKeyPress
'
'            Dim xDesconto As Currency
'
'            With MSHFDetalhes
'                   Select Case KeyAscii
'                            Case vbKeyUp
'                                   SMarcarLinhaAtiva MSHFDetalhes.Row, MSHFDetalhes
'                            Case vbKeyReturn
'                                    Select Case .Col
'                                              Case 1 'Código
'                                                      If Trim(.Text) = vbNullString Then
'                                                         CommandButtonOpcoes(1).SetFocus
'                                                      Else
'                                                          .Text = F_Zero(.Text, 4)
'                                                          If Left$(UCase(.Text), 3) <> "ZAP" Then .Text = "ZAP-" & .Text
'                                                          If F_BuscaNasGrades(.Text) > 0 Then
'                                                             S_ErroBox "Produto já Escolhido", _
'                                                                       "O Sistema localizou o produto já adicionado neste pedido.  Se deseja ter mais deste produto modifique a quantidade do mesmo...", _
'                                                                       "Produto Duplicado..."
'                                                             .TextMatrix(.Row, 1) = vbNullString: .SetFocus
'                                                          Else
'                                                              If rstProdutos.RecordCount > 0 Then rstProdutos.MoveFirst
'                                                              rstProdutos.Find "Codigo='" & .Text & "'"
'                                                              If Not rstProdutos.EOF Then
'                                                                 If IniProductControl Then
'                                                                    If rstProdutos!EstoqueDisponivel <= 0 Then
'                                                                       If rstProdutos!EstoqueDisponivel < (rstProdutos!EstoqueMaximo * -1) Then
'                                                                           S_ErroBox "Limite de venda futura...", _
'                                                                                         "Voce atingiu o limite negativo expresso pelo campo Maximo para venda futura.  Solicite uma compra urgentemente.", _
'                                                                                         "Estoque Negativo..."
'                                                                          .TextMatrix(.Row, 1) = vbNullString: .SetFocus
'                                                                       End If
'                                                                    Else
'                                                                        If MsgBox("O produto selecionado não tem disponibilidade no momento.  Deseja efetuar venda futura ?", vbInformation + vbYesNo + vbDefaultButton2, "Estoque...") = vbNo Then
'                                                                           .TextMatrix(.Row, 1) = vbNullString: .SetFocus
'                                                                        End If
'                                                                    End If
'                                                                 End If
'                                                                 .TextMatrix(.Row, 0) = rstProdutos!ID_Produto
'                                                                 If Not IsNull(rstProdutos!Descricao) Then .TextMatrix(.Row, 2) = rstProdutos!Descricao
'                                                                 If Not IsNull(rstProdutos!ValorVenda) Then .TextMatrix(.Row, 3) = Format(rstProdutos!ValorVenda, cMaskCurrency)
'                                                                 .TextMatrix(.Row, 4) = Round((rstProdutos!ValorVenda * CDbl(txtCoeficiente.Text)) / 100, 2)
'                                                                 .TextMatrix(.Row, 7) = Format(IsNull(rstProdutos!Peso), 0, rstProdutos!Peso, cMaskCurrency)
'                                                                 .Col = 5: .SetFocus
'                                                                 S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
'                                                              Else
'                                                                   S_ErroBox "Produto não foi localizado...", _
'                                                                                 "O código do produto informado não foi localizado no cadastro de produto.  verifique se realmente existe pelo cadastro de produtos.", _
'                                                                                 "Não foi localizada a peça."
'                                                                   .Col = 1: .Text = vbNullString: .SetFocus
'                                                              End If
'                                                          End If
'                                                      End If
'                                              Case 2 'Descrição
'                                                     .Col = 3
'                                                     S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
'                                              Case 3 'Lista /Unitário
'                                                     .Col = 4
'                                                     S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
'                                              Case 4 'Unitario / Quantidade
'                                                     .Col = 5
'                                                     S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
'                                              Case 5 'Qtde / Descontos
'                                                     If Trim(.Text) = vbNullString Then .Text = 1
'                                                     xValor = CDbl(.TextMatrix(.Row, 4))
'                                                     xQuantidade = CDbl(.TextMatrix(.Row, 5))
'                                                     .TextMatrix(.Row, 6) = Format(xValor * xQuantidade, cMaskCurrency)
'
'                                                     If .TextMatrix(.Rows - 1, 1) <> vbNullString Then .AddItem vbNullString
'                                                     .Col = 1
'                                                     .Row = .Rows - 1
'                                                     S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
'
'                                                     SCalculoTotalNaGrade
'                                                     SLastLine MSHFDetalhes
'                                                     .SetFocus
'                                              Case 6
'                                                    If .Row <= .Rows - 1 Then
'                                                       .Row = .Rows - 1
'                                                       .Col = 1
'                                                       If .Text <> vbNullString Then .AddItem vbNullString
'                                                    End If
'
'                                                    S_FlexColor &HE0E0E0, &H80000005, MSHFDetalhes
'
'                                                    .SetFocus
'                                                    .Row = .Rows - 1
'                                                    .Col = 1
'                                                    S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
'                                                    .SetFocus
'
'                                                    SCalculoTotalNaGrade
'                                                    SLastLine MSHFDetalhes
'                                    End Select
'                            Case vbKeyBack
'                                    If .Col = 1 Or .Col = 4 Or .Col = 5 Then
'                                       If Trim(.Text) <> vbNullString Then
'                                          S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
'                                          .Text = Left(.Text, Len(.Text) - 1)
'                                       End If
'                                    End If
'                            Case 44
'                                   If .Col = 1 Or .Col = 4 Or .Col = 5 Then .Text = .Text + Chr(KeyAscii)
'                            Case Else
'                                   If .Col = 1 Or .Col = 4 Or .Col = 5 Then .Text = .Text + Chr(KeyAscii)
'                   End Select
'            End With
'
'            Exit Sub
'
'GoMSHFDetalhes:
'               MSHFDetalhes.Col = 0: MSHFDetalhes.Row = 1
'               SMarcarCelularAtiva MSHFDetalhes.Col, MSHFDetalhes.Row, MSHFDetalhes
'               MSHFDetalhes.SetFocus
'
'               S_EndOFMessage
'               Exit Sub
'
'errMshfDetalhesKeyPress:
'            S_ErroBox "Erro de digitação.", _
'                      "Houve algum erro em alguma celula.  Verifique.", _
'                      "Validação de Digitação."
'            Exit Sub
'End Sub
'
'Private Sub MSHFDetalhes_KeyUp(KeyCode As Integer, Shift As Integer)
'          KeyCode = Asc(UCase(Chr(KeyCode)))
'
'          Select Case KeyCode
'                   Case vbKeyDelete: SExcluidoItemDoCompras
'          End Select
'End Sub
'
'Private Sub MSHFFichaFinanceiro_DblClick()
'          With MSHFFichaFinanceiro
'                 rstCompras.Find "ID_Compras=" & .TextMatrix(.Row, 1)
'                 If Not rstCompras.EOF Then SToLoad
'          End With
'End Sub
'
'Private Sub MSHFlexGridCheque_Click()
'          SMarcarCelularAtiva MSHFlexGridCheque.Col, MSHFlexGridCheque.Row, MSHFlexGridCheque
'End Sub
'
'Private Sub MSHFlexGridCheque_KeyPress(KeyAscii As Integer)
'           If IniToEnvironmentTratamentoDeErros Then
'              'on error GoTo 0
'           Else
'               'on error GoTo errGoMSHFlexGridCheque
'           End If
'
'            Dim xDesconto As Currency
'
'            With MSHFlexGridCheque
'                   Select Case KeyAscii
'                            Case vbKeyReturn
'                                    Select Case .Col
'                                              Case 1 'Banco
'                                                      If Trim(.Text) = vbNullString Then
'                                                         CommandButtonOpcoes(4).SetFocus
'                                                      Else
'                                                          .Col = 2:
'                                                          S_ToMarkActiveCell .Col, .Row, MSHFlexGridCheque
'                                                      End If
'                                              Case 2 'Agencia
'                                                     .Col = 3
'                                                     S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
'                                              Case 3 'Conta
'                                                     .Col = 4
'                                                     S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
'                                              Case 4 'Cheque
'                                                     .AddItem vbNullString
'                                                     .Col = 1
'                                                     .Row = .Rows - 1
'                                                     S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
'                                                     SLastLine MSHFDetalhes
'                                                     .SetFocus
'                                              Case 5 'Valor
'                                                     .Col = 6
'                                                     S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
'                                              Case 6
'                                                     If .Row <= .Rows - 1 Then
'                                                       .Row = .Rows - 1
'                                                       .Col = 1
'                                                       If .Text <> vbNullString Then .AddItem vbNullString
'                                                    End If
'                                                    S_FlexColor &HE0E0E0, &H80000005, MSHFDetalhes
'                                                    SLastLine MSHFDetalhes
'                                    End Select
'                            Case vbKeyBack
'                                    If Trim(.Text) <> vbNullString Then
'                                       S_ToMarkActiveCell .Col, .Row, MSHFDetalhes
'                                       .Text = Left(.Text, Len(.Text) - 1)
'                                    End If
'                            Case 44
'                                   If .Col >= 1 And .Col <= 4 Then
'                                       If KeyAscii >= 48 Or KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
'                                   End If
'                            Case Else
'                                   If .Col >= 1 And .Col <= 4 Then
'                                       If KeyAscii >= 48 Or KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
'                                   End If
'                   End Select
'            End With
'
'            Exit Sub
'
'GoMSHFDetalhes:
'               With MSHFlexGridCheque
'                     .Col = 0: .Row = 1
'                     SMarcarCelularAtiva .Col, .Row, MSHFlexGridCheque
'                     .SetFocus
'               End With
'
'               S_EndOFMessage
'               Exit Sub
'
'errGoMSHFlexGridCheque:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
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
'Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
'        Select Case Button.Key
'               Case "keyExit": SToExit
'               Case "keyGrid": SToGrid
'               Case "keyNew"
'                       If IniToShowGridMain Then ListViewCompras.Visible = False
'                       SToNew
'               Case "keySave": SToSave False
'               Case "keyExclude": SToExclude
'               Case "keySearch": SToSearch
'               Case "keyReport": SToReport
'               Case "keyLast": SToLastRegister
'               Case "keyNext": SToNextRegister
'               Case "keyPrevious": SToPreviousRegister
'               Case "keyFirst": SToFirstRegister
'        End Select
'End Sub
'
'Private Sub txtAutomatico_Change()
'        S_Message "Ativando auto busca pelo ID do Cliente..."
'                        If Trim(txtAutomatico.Text) <> vbNullString Then
'                            With rstCompras
'                                   If .RecordCount > 0 Then .MoveFirst
'                                   .Find "ID_Compras=" & txtAutomatico.Text
'                                   If Not .EOF Then SToLoad
'                            End With
'                        End If
'
'        S_EndOFMessage
'End Sub
'
'Private Sub txtDesconto_GotFocus()
'         With txtDesconto
'                .SelLength = .MaxLength
'                .BackColor = IniColorGoFocus
'         End With
'End Sub
'
'Private Sub txtDesconto_KeyPress(KeyAscii As Integer)
'          If KeyAscii = vbKeyReturn Then
'             If FCompras("Desconto") Then
'                MSHFDetalhes.Col = 1
'                MSHFDetalhes.SetFocus
'             End If
'          End If
'End Sub
'
'Private Sub txtDesconto_LostFocus()
'          txtDesconto.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtObservacao_GotFocus()
'          With txtObservacao
'                 .SelLength = .MaxLength
'                 .BackColor = IniColorGoFocus
'          End With
'End Sub
'
'Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
'          If KeyAscii = vbKeyReturn Then CommandButtonOpcoes(4).SetFocusq
'End Sub
'
'Private Sub txtObservacao_LostFocus()
'          txtObservacao.BackColor = IniColorLostFocus
'End Sub
Private Sub CommandButtonOpcoes_Click(Index As Integer)

End Sub
