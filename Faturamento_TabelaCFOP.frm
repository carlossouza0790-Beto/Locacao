VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "fm20.dll"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FaturamentoTabelaCFOP 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) CFOP - Código Fiscal de Operação"
   ClientHeight    =   7890
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12180
   Icon            =   "Faturamento_TabelaCFOP.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   7890
   ScaleWidth      =   12180
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6015
      Left            =   10560
      ScaleHeight     =   6015
      ScaleWidth      =   1815
      TabIndex        =   33
      Top             =   1200
      Width           =   1815
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   34
         ToolTipText     =   "Relatórios"
         Top             =   1320
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Relatório"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Faturamento_TabelaCFOP.frx":17B2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   35
         ToolTipText     =   "Pesquisa"
         Top             =   2040
         Width           =   1575
         _ExtentX        =   2778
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
         Picture         =   "Faturamento_TabelaCFOP.frx":34BC
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   36
         ToolTipText     =   "Exclusão de cliente."
         Top             =   2880
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Excluir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Faturamento_TabelaCFOP.frx":430E
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   37
         ToolTipText     =   "Gravar ou Alterar um cliente."
         Top             =   3720
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Gravar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Faturamento_TabelaCFOP.frx":4628
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   38
         ToolTipText     =   "Incluir um novo cliente"
         Top             =   4560
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Novo"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Faturamento_TabelaCFOP.frx":4A7A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   39
         ToolTipText     =   "Sair do cadastro de cliente."
         Top             =   5400
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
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
         Picture         =   "Faturamento_TabelaCFOP.frx":535C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   990
         TabIndex        =   40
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
         Picture         =   "Faturamento_TabelaCFOP.frx":54BB
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   960
         TabIndex        =   41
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
         Picture         =   "Faturamento_TabelaCFOP.frx":610D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   120
         TabIndex        =   42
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
         Picture         =   "Faturamento_TabelaCFOP.frx":6D5F
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   120
         TabIndex        =   43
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
         Picture         =   "Faturamento_TabelaCFOP.frx":79B1
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameCFOP 
      Height          =   5655
      Index           =   0
      Left            =   40
      TabIndex        =   14
      Top             =   1200
      Width           =   10455
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   3000
         Picture         =   "Faturamento_TabelaCFOP.frx":8603
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   2040
         Width           =   375
      End
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   3000
         Picture         =   "Faturamento_TabelaCFOP.frx":A2FD
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   1680
         Width           =   375
      End
      Begin VB.TextBox txtDescricaoCarimboTwo 
         BackColor       =   &H00F0F0F0&
         Height          =   300
         Left            =   3360
         MaxLength       =   30
         TabIndex        =   28
         ToolTipText     =   "Informe a descrição resumida do CFOP."
         Top             =   2040
         Width           =   3855
      End
      Begin VB.TextBox txtDescricaoCarimboOne 
         BackColor       =   &H00F0F0F0&
         Height          =   300
         Left            =   3360
         MaxLength       =   30
         TabIndex        =   27
         ToolTipText     =   "Informe a descrição resumida do CFOP."
         Top             =   1680
         Width           =   3855
      End
      Begin VB.Frame FrameCFOP 
         Caption         =   "Nota Fiscal"
         Height          =   735
         Index           =   2
         Left            =   2160
         TabIndex        =   25
         Top             =   2400
         Width           =   5055
         Begin VB.OptionButton OptionNF 
            Caption         =   "Faturamento"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   7
            Top             =   240
            Width           =   1455
         End
         Begin VB.OptionButton OptionNF 
            Caption         =   "Devolução"
            Height          =   255
            Index           =   1
            Left            =   1800
            TabIndex        =   8
            Top             =   240
            Width           =   1335
         End
         Begin VB.OptionButton OptionNF 
            Caption         =   "Retorno"
            Height          =   255
            Index           =   2
            Left            =   3480
            TabIndex        =   9
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame FrameCFOP 
         Caption         =   "Complemento da Nota Fiscal"
         Height          =   1335
         Index           =   3
         Left            =   7440
         TabIndex        =   24
         Top             =   1800
         Width           =   2895
         Begin VB.CheckBox CheckNF 
            Caption         =   "Gera Duplicata ?"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   10
            Top             =   240
            Width           =   2655
         End
         Begin VB.CheckBox CheckNF 
            Caption         =   "Notas Fiscais de Serviço ?"
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   11
            Top             =   480
            Width           =   2655
         End
         Begin VB.CheckBox CheckNF 
            Caption         =   "Nota Fiscal Triangular ?"
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   12
            Top             =   720
            Width           =   2655
         End
         Begin VB.CheckBox CheckNF 
            Caption         =   "Amostra ?"
            Height          =   255
            Index           =   3
            Left            =   120
            TabIndex        =   13
            Top             =   960
            Width           =   2655
         End
      End
      Begin VB.TextBox txtZonaFranca 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   7800
         MaxLength       =   2
         TabIndex        =   4
         Text            =   "0"
         ToolTipText     =   "Informe a descrição resumida do CFOP."
         Top             =   1320
         Width           =   1935
      End
      Begin SimpleCombo.Combo ComboTipoDeEstoque 
         Height          =   315
         Left            =   2160
         TabIndex        =   3
         ToolTipText     =   "Informe o tipo de movimentação que ocorrerá no Estoque."
         Top             =   1320
         Width           =   3735
         _ExtentX        =   6588
         _ExtentY        =   556
         AutoDropDown    =   -1  'True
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
      Begin VB.TextBox txtDescricaoCompleta 
         BackColor       =   &H00FFFFFF&
         Height          =   660
         Left            =   2160
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   2
         ToolTipText     =   "Informe a descrição mais completa, detalhada do CFOP. (Tamanho 100 Posições)"
         Top             =   600
         Width           =   7575
      End
      Begin VB.TextBox txtDescricaoResumida 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   6120
         MaxLength       =   30
         TabIndex        =   1
         ToolTipText     =   "Informe a descrição resumida do CFOP."
         Top             =   240
         Width           =   3615
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   0
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   19
         Top             =   1800
         Visible         =   0   'False
         Width           =   975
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
         Left            =   1320
         MaxLength       =   20
         TabIndex        =   18
         Top             =   960
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtCFOP 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2160
         MaxLength       =   5
         TabIndex        =   0
         ToolTipText     =   "Informe o código do CFOP"
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox txtIDCFOP 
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
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   40
         TabIndex        =   16
         Top             =   960
         Visible         =   0   'False
         Width           =   1095
      End
      Begin MSComctlLib.ListView ListViewCFOP 
         Height          =   2295
         Left            =   2160
         TabIndex        =   15
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   3240
         Width           =   8175
         _ExtentX        =   14420
         _ExtentY        =   4048
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   0
         BackColor       =   16777215
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin SimpleCombo.Combo ComboCarimbosOne 
         Height          =   315
         Left            =   2160
         TabIndex        =   5
         ToolTipText     =   "Informe o carimbo que irão para nota fiscal"
         Top             =   1680
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         AutoDropDown    =   -1  'True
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
      Begin SimpleCombo.Combo ComboCarimboTwo 
         Height          =   315
         Left            =   2160
         TabIndex        =   6
         ToolTipText     =   "Informe o carimbo que irão para nota fiscal"
         Top             =   2040
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         AutoDropDown    =   -1  'True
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
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Carimbos:"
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
         Left            =   1140
         TabIndex        =   26
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   1717
         Width           =   915
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "% da Zona Franca:"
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
         Left            =   6015
         TabIndex        =   23
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   1350
         Width           =   1695
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Estoque:"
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
         Left            =   510
         TabIndex        =   22
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   1350
         Width           =   1545
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição Completa:"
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
         Left            =   165
         TabIndex        =   21
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   630
         Width           =   1890
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição Resumida:"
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
         Left            =   4065
         TabIndex        =   20
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   240
         Width           =   1950
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   9840
         Picture         =   "Faturamento_TabelaCFOP.frx":BFF7
         Top             =   120
         Width           =   480
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Código do CFOP:"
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
         Left            =   240
         TabIndex        =   17
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   270
         Width           =   1815
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   1170
      Left            =   0
      TabIndex        =   31
      Top             =   0
      Width           =   12180
      _ExtentX        =   21484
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
      Picture         =   "Faturamento_TabelaCFOP.frx":D7A9
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   12120
      Y1              =   7320
      Y2              =   7320
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   10560
      TabIndex        =   32
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   7440
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      Picture         =   "Faturamento_TabelaCFOP.frx":D7C5
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
End
Attribute VB_Name = "FaturamentoTabelaCFOP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstCFOP As New ADODB.Recordset
Dim SqlViewCFOP As String

Dim pRecordCountActual
Dim LiCFOPID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SToKeyPress()
        Select Case Screen.ActiveControl.Name
               Case "ComboCarimbosOne": butTable(0).Value = True
               Case "ComboCarimboTwo": butTable(1).Value = True
        End Select
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstCFOP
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
          S_Reports "rptFaturamentoTabelaCFOP.rpt", "Faturamento_TabelaCFOP", cOpcaoDireta, IIf(Trim(txtIDCFOP.Text) = vbNullString, 0, txtIDCFOP.Text)
          S_EndOFMessage
End Sub

Private Sub SViewCFOP()
        Dim Criterio As String
        
        Let Criterio = "ID_CFOP=" & Trim(Mid((ListViewCFOP.SelectedItem.Key), 4, Len(ListViewCFOP.SelectedItem.Key) - 3))
        
        With rstCFOP
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SListViewCFOP()
        S_Message "Carregando Consulta..."
                  Dim rstListViewCFO As New ADODB.Recordset
                  Dim SqlViewListViewCFO As String
                  
                  Let SqlViewListViewCFO = "SPFaturamento_ListViewCFOPTipodeEstoque"
                  Set rstListViewCFO = CreateObject("ADODB.RecordSet")
                  Set rstListViewCFO.ActiveConnection = CnnConexao
                  rstListViewCFO.Open SqlViewListViewCFO, , adOpenForwardOnly, adLockReadOnly
                  
        S_Message "Cria o cabecalho..."
                    With ListViewCFOP
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "CFOP", 1000, lvwColumnLeft
                           .ColumnHeaders.Add , , "Descrição Resumida", 3000, lvwColumnLeft
                           .ColumnHeaders.Add , , "Tipo de Estoque", 2000, lvwColumnLeft
                     End With
                     
        S_Message "Carga de registro..."
                  With rstListViewCFO
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiCFOPID = ListViewCFOP.ListItems.Add(, "ID" & Str(!ID_CFOP), !ID_CFOP)
                                   LiCFOPID.SubItems(1) = IIf(IsNull(!CFOP), vbNullString, !CFOP)
                                   LiCFOPID.SubItems(2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                   LiCFOPID.SubItems(3) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                   
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewCFO.Close
        Set rstListViewCFO = Nothing
        S_ListViewColor Me, ListViewCFOP, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstCFOP, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstCFOP, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstCFOP, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstCFOP, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
               .PassVarWhoParameters = "Faturamento_TabelaCFOP|ID_CFOP/CFOP/DescricaoResumida|ID_CFOP/CFOP/DescricaoResumida|0|2"
               .Show
        End With
        S_EndOFMessage
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoSToExclude
        End If

        If Trim(txtIDCFOP.Text) = vbNullString Then
           S_ErroBox "Sem CFOP ativa...", "Para poder excluir é necessário que a CFOP esta ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If
                    
        If MsgBox("Deseja realmente Excluir esta Condições de Pagamento ?", _
                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                      "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
                    
        S_Message "Excluindo registro..."
                        If F_ExcludeRegister("Faturamento_TabelaCFOP", txtIDCFOP.Text, "CFOP") Then
                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                           SToNew
                           rstCFOP.Requery
                        Else
                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                        End If
                        SListViewCFOP
                    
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
           'on error GoTo 0
        Else
           'on error GoTo errGoSToSave
        End If

        S_Message "Consistindo  dados para gravação..."
                  If Not FCFOP("Descricao") Then Exit Sub
                     
        S_Message "Gravando..."
                    With rstCFOP
                           If Trim(txtIDCFOP.Text) = vbNullString Then
                               .AddNew
                           Else
                                .Find "ID_CFOP=" & txtIDCFOP.Text, , adSearchBackward
                                If Not rstCFOP.EOF Then
                                   If MsgBox("CFOP já existe, Deseja altera-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                Else
                                    .AddNew
                                End If
                            End If
                    
                            !CFOP = IIf(Trim(txtCFOP.Text) = vbNullString, Null, txtCFOP.Text)
                            !DescricaoResumida = IIf(Trim(txtDescricaoResumida.Text) = vbNullString, Null, txtDescricaoResumida.Text)
                            !DescricaoCompleta = IIf(Trim(txtDescricaoCompleta.Text) = vbNullString, Null, txtDescricaoCompleta.Text)
                            !ID_TipoDeEstoque = ComboTipoDeEstoque.ID
                            !PorcentoZonaFranca = CDbl(IIf(Trim(txtZonaFranca.Text) = vbNullString, "0", txtZonaFranca.Text))
                            If OptionNF(0).Value Then
                               !TipoDeNF = 1
                            ElseIf OptionNF(1).Value Then
                                   !TipoDeNF = 2
                            ElseIf OptionNF(2).Value Then
                                   !TipoDeNF = 3
                            End If
                            !FlagGeraDuplicata = IIf(CheckNF(0).Value = 1, True, False)
                            !FlagNFServico = IIf(CheckNF(1).Value = 1, True, False)
                            !FlagNFTriangular = IIf(CheckNF(2).Value = 1, True, False)
                            !FlagAmostra = IIf(CheckNF(3).Value = 1, True, False)
                            !ID_CarimboOne = ComboCarimbosOne.ID
                            !ID_CarimboTwo = ComboCarimboTwo.ID
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update
                            
                            SPosicionamento
                   End With
                   
        SListViewCFOP
        
        S_LockButton Me, False
        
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
           'on error GoTo 0
        Else
           'on error GoTo errGoSToNew
        End If
        
        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                             If TypeOf Controles Is Combo Then Controles.ID = 0
                             If TypeOf Controles Is OptionButton Then Controles.Value = False
                             If TypeOf Controles Is CheckBox Then Controles.Value = 0
                        Next
                        OptionNF(0).Value = True
                        txtCFOP.SetFocus
        
        S_LockButton Me, False
        Let pRecordCountActual = rstCFOP.RecordCount
        S_ShotCutKeyBaseboard rstCFOP.AbsolutePosition, rstCFOP.RecordCount, Me
        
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
              'on error GoTo 0
           Else
              'on error GoTo errGoSToLoad
           End If
        
        SToNew
        
        With rstCFOP
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
                          txtIDCFOP.Text = !ID_CFOP
                          txtCFOP.Text = IIf(IsNull(!CFOP), vbNullString, !CFOP)
                          txtDescricaoResumida.Text = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                          txtDescricaoCompleta.Text = IIf(IsNull(!DescricaoCompleta), vbNullString, !DescricaoCompleta)
                          ComboTipoDeEstoque.ID = !ID_TipoDeEstoque
                          txtZonaFranca.Text = Format(!PorcentoZonaFranca, cMaskCurrency)
                          If !TipoDeNF = 1 Then
                             OptionNF(0).Value = True
                          ElseIf !TipoDeNF = 2 Then
                                 OptionNF(1).Value = True
                          ElseIf !TipoDeNF = 3 Then
                                 OptionNF(2).Value = True
                          End If
                          CheckNF(0).Value = IIf(!FlagGeraDuplicata, 1, 0)
                          CheckNF(1).Value = IIf(!FlagNFServico, 1, 0)
                          CheckNF(2).Value = IIf(!FlagNFTriangular, 1, 0)
                          CheckNF(3).Value = IIf(!FlagAmostra, 1, 0)
                          ComboCarimbosOne.ID = !ID_CarimboOne
                          txtDescricaoCarimboOne.Text = ComboCarimbosOne.Column(2)
                          ComboCarimboTwo.ID = !ID_CarimboTwo
                          txtDescricaoCarimboTwo.Text = ComboCarimboTwo.Column(2)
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

Private Function FCFOP(Aba As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "CFOP"
                    If Trim(txtCFOP.Text) = vbNullString Then
                       S_ErroBox "O código do CFOP não foi preenchido...", _
                                 "Informe o código do CFOP que deseja.", _
                                 "Validação de Campo - Código do CFOP."
                       Flag = False
                    End If
               Case "DescricaoResumida"
                    If Trim(txtDescricaoResumida.Text) = vbNullString Then
                       S_ErroBox "A Descrição Resumida não foi preenchida...", _
                                 "Informe uma Descrição Resumida.", _
                                 "Validação de Campo - Descrição Resumida."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case Aba
                  Case "CFOP": txtCFOP.SetFocus
                  Case "DescricaoResumida": txtDescricaoResumida.SetFocus
           End Select
        End If
        
        FCFOP = Flag
        S_EndOFMessage
End Function

Private Sub butTable_Click(Index As Integer)
        With ToolsSensitiveSearch
             Select Case Index
                    Case 0
                        .PassVarWhoParameters = "Faturamento_TabelaCarimbos|ID_Carimbo/Codigo/ID_Posicao|ID_Carimbo/Codigo/ID_Posicao|0|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "ComboCarimbosOne"
                    Case 1
                        .PassVarWhoParameters = "Faturamento_TabelaCarimbos|ID_Carimbo/Codigo/ID_Posicao|ID_Carimbo/Codigo/ID_Posicao|0|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "ComboCarimboTwo"
             End Select
            .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub CheckNF_Click(Index As Integer)
        Dim CountCheckNF As Integer
        
        For CountCheckNF = 0 To CheckNF.Count - 1
            CheckNF(CountCheckNF).FontBold = IIf(CheckNF(CountCheckNF).Value = 1, True, False)
        Next
        CheckNF(Index).FontBold = IIf(CheckNF(Index).Value = 1, True, False)
End Sub

Private Sub ComboCarimbosOne_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub ComboCarimbosOne_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtDescricaoCarimboOne.Text = ComboCarimboTwo.Column(2)
           ComboCarimboTwo.SetFocus
        End If
End Sub

Private Sub ComboCarimbosOne_LostFocus()
        If ComboCarimbosOne.ID > 0 Then
           txtDescricaoCarimboOne.Text = ComboCarimbosOne.Column(2)
        End If
End Sub

Private Sub ComboCarimboTwo_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub ComboCarimboTwo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtDescricaoCarimboTwo.Text = ComboCarimboTwo.Column(2)
           OptionNF(0).SetFocus
        End If
End Sub

Private Sub ComboCarimboTwo_LostFocus()
        If ComboCarimboTwo.ID > 0 Then
           txtDescricaoCarimboTwo.Text = ComboCarimboTwo.Column(2)
        End If
End Sub

Private Sub ComboTipoDeEstoque_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtZonaFranca.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniToShowShortcutKeyboardKeys Then
           Select Case KeyCode
                  Case vbKeyF3: SToKeyPress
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
                               Case 0: txtCFOP.SetFocus
                               Case 1: ListViewCFOP.SetFocus
                               Case Else
                                    Let CountControl = 0
                                    txtCFOP.SetFocus
                        End Select
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoForm_Load
        End If
        
        S_Message "Janela da Tabela de CFOP..."
                  Let VersaoWin = "V1.0.0.1 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Tabela CFOP - Código Fiscal de Operações", "CFOP", False, True
                  txtDescricaoCarimboOne.BackColor = RGB(192, 223, 239)
                  txtDescricaoCarimboTwo.BackColor = RGB(192, 223, 239)
                  Show
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Faturamento_TabelaCFOP") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabelaCbo_TipoDeEstoque") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabelaCbo_PosicaoDoCarimbo") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SPFaturamento_CboCarimbos") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo Senteça de conexão..."
                    Let SqlViewCFOP = "Select * " & _
                                      "From Faturamento_TabelaCFOP " & _
                                            "Where ((Faturamento_TabelaCFOP.FlagExclusao)=False) " & _
                                            "Order By Faturamento_TabelaCFOP.CFOP"
                                            
        S_Message "Carregando combo..."
                  Dim rstComboTipodeEstoque As New ADODB.Recordset
                  Dim SqlViewTipoDeEstoque As String
                  
                  Let SqlViewTipoDeEstoque = "SystemTabelaCbo_TipoDeEstoque"
                  Set rstComboTipodeEstoque = CreateObject("ADODB.RecordSet")
                  Set rstComboTipodeEstoque.ActiveConnection = CnnConexao
                  rstComboTipodeEstoque.Open SqlViewTipoDeEstoque, , adOpenForwardOnly, adLockReadOnly
                  With rstComboTipodeEstoque
                       If .RecordCount > 0 Then .MoveFirst
                       ComboTipoDeEstoque.DataArray = .GetRows(.RecordCount)
                       .Close
                       Set rstComboTipodeEstoque = Nothing
                  End With
                  
                  'Carimbos
                  Dim rstComboCarimbo As New ADODB.Recordset
                  Dim SqlViewCarimbo As String
                  
                  Let SqlViewCarimbo = "SPFaturamento_CboCarimbos"
                  Set rstComboCarimbo = CreateObject("ADODB.RecordSet")
                  Set rstComboCarimbo.ActiveConnection = CnnConexao
                  rstComboCarimbo.Open SqlViewCarimbo, , adOpenForwardOnly, adLockReadOnly
                  With rstComboCarimbo
                       If .RecordCount > 0 Then
                          .MoveFirst
                          ComboCarimbosOne.DataArray = .GetRows(.RecordCount)
                       End If
                       If .RecordCount > 0 Then
                          .MoveFirst
                          ComboCarimboTwo.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstComboCarimbo = Nothing
                  End With
        
        S_Message "Abrindo banco de dados..."
                  Set rstCFOP = CreateObject("ADODB.RecordSet")
                  Set rstCFOP.ActiveConnection = CnnConexao
                  rstCFOP.Open SqlViewCFOP, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  Let CountControl = 1
                  S_ShotCutKeyBaseboard rstCFOP.AbsolutePosition, rstCFOP.RecordCount, Me
                  Let pRecordCountActual = rstCFOP.RecordCount
                  SListViewCFOP
        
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
        'on error Resume Next
        
        rstCFOP.Close
        Set rstCFOP = Nothing
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewCFOP_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewCFOP, ColumnHeader.Index - 1
End Sub

Private Sub ListViewCFOP_DblClick()
        SViewCFOP
End Sub

Private Sub ListViewCFOP_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewCFOP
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

Private Sub OptionNF_Click(Index As Integer)
        Dim CountOptionNF As Integer
        
        For CountOptionNF = 0 To OptionNF.Count - 1
            OptionNF(CountOptionNF).FontBold = False
        Next
        OptionNF(Index).FontBold = True
        
        If OptionNF(1).Value Or OptionNF(2).Value Then
           CheckNF(0).Value = 0: CheckNF(0).Enabled = False
           CheckNF(2).Value = 0: CheckNF(2).Enabled = False
        Else
           CheckNF(0).Enabled = True
           CheckNF(2).Enabled = True
        End If
End Sub

Private Sub OptionNF_KeyPress(Index As Integer, KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then CheckNF(0).SetFocus
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do CFOP..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstCFOP
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_CFOP=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If
                    
        S_EndOFMessage
End Sub

Private Sub txtCFOP_Change()
        Me.Caption = VersaoWin & " " & txtCFOP.Text
        S_LockButton Me, True
End Sub

Private Sub txtCFOP_GotFocus()
        With txtCFOP
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCFOP_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FCFOP("CFOP") Then
               With rstCFOP
                    If .RecordCount > 0 Then .MoveFirst
                    .Find "CFOP='" & txtCFOP.Text & "'"
                    If Not .EOF Then SToLoad
               End With
            End If
            txtDescricaoResumida.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 47 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCFOP_LostFocus()
        txtCFOP.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescricaoCompleta_Change()
        S_LockButton Me, True
End Sub

Private Sub txtDescricaoCompleta_GotFocus()
        With txtDescricaoCompleta
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricaoCompleta_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboTipoDeEstoque.SetFocus
End Sub

Private Sub txtDescricaoCompleta_LostFocus()
        txtDescricaoCompleta.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescricaoResumida_Change()
        S_LockButton Me, True
End Sub

Private Sub txtDescricaoResumida_GotFocus()
        With txtDescricaoResumida
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricaoResumida_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FCFOP("DescricaoResumida") Then txtDescricaoCompleta.SetFocus
        End If
End Sub

Private Sub txtDescricaoResumida_LostFocus()
        txtDescricaoResumida.BackColor = IniColorLostFocus
End Sub

Private Sub txtZonaFranca_Change()
        S_LockButton Me, True
End Sub

Private Sub txtZonaFranca_GotFocus()
        With txtZonaFranca
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtZonaFranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            ComboCarimbosOne.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 47 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub
