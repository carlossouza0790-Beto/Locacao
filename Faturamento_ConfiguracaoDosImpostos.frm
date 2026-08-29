VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form FaturamentoConfiguracaoDosImpostos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Impostos..."
   ClientHeight    =   7245
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11565
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7245
   ScaleWidth      =   11565
   Begin VB.PictureBox PictureMenu 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5775
      Left            =   10560
      ScaleHeight     =   5775
      ScaleWidth      =   975
      TabIndex        =   50
      Top             =   960
      Width           =   975
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   510
         TabIndex        =   51
         ToolTipText     =   "Ir para o próximo cliente."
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
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":0000
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   480
         TabIndex        =   52
         ToolTipText     =   "Ir para a último cliente."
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
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":0C52
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   53
         ToolTipText     =   "Relatórios"
         Top             =   1320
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
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":18A4
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   54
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
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":74C6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   55
         ToolTipText     =   "Exclusão do cliente."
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
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":8318
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   56
         ToolTipText     =   "Gravar ou Alterar um Cliente."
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
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":A452
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   57
         ToolTipText     =   "Incluir uma novo Cliente."
         Top             =   4320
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
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":A8A4
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   58
         ToolTipText     =   "Ir para a primeiro cliente."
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
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":10B4A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   59
         ToolTipText     =   "Voltar para o cliente anterior."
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
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":1179C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   60
         ToolTipText     =   "Sair do cadastro de Cliente."
         Top             =   5160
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
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":123EE
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameBloqueio 
      Height          =   5895
      Index           =   0
      Left            =   60
      TabIndex        =   17
      Top             =   960
      Width           =   10455
      Begin VB.TextBox txtAliquotaReducaoIPI 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   5160
         MaxLength       =   12
         ScrollBars      =   2  'Vertical
         TabIndex        =   9
         ToolTipText     =   "Valor da Aliquota de redução do IPI"
         Top             =   2280
         Width           =   2175
      End
      Begin VB.TextBox txtBaseReducaoIPI 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   2880
         MaxLength       =   12
         ScrollBars      =   2  'Vertical
         TabIndex        =   8
         ToolTipText     =   "Valor da base de redução do IPI"
         Top             =   2280
         Width           =   2295
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   11
         Left            =   9600
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":12840
         Style           =   1  'Graphical
         TabIndex        =   47
         Top             =   2880
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   10
         Left            =   8160
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":1453A
         Style           =   1  'Graphical
         TabIndex        =   46
         Top             =   2880
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   9
         Left            =   6600
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":16234
         Style           =   1  'Graphical
         TabIndex        =   45
         Top             =   2880
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   8
         Left            =   5040
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":17F2E
         Style           =   1  'Graphical
         TabIndex        =   44
         Top             =   2880
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   7
         Left            =   3480
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":19C28
         Style           =   1  'Graphical
         TabIndex        =   43
         Top             =   2880
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   6
         Left            =   1800
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":1B922
         Style           =   1  'Graphical
         TabIndex        =   42
         Top             =   2880
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   5
         Left            =   2520
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":1D61C
         Style           =   1  'Graphical
         TabIndex        =   41
         Top             =   2280
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   4
         Left            =   5160
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":1F316
         Style           =   1  'Graphical
         TabIndex        =   40
         Top             =   1680
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   3
         Left            =   2520
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":21010
         Style           =   1  'Graphical
         TabIndex        =   39
         Top             =   1680
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   2
         Left            =   9600
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":22D0A
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   2520
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":24A04
         Style           =   1  'Graphical
         TabIndex        =   37
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   9240
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":266FE
         Style           =   1  'Graphical
         TabIndex        =   36
         Top             =   480
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   9615
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":283F8
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   480
         Width           =   375
      End
      Begin SimpleCombo.Combo comboINSS 
         Height          =   315
         Left            =   8520
         TabIndex        =   15
         Top             =   2880
         Width           =   1065
         _ExtentX        =   1879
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
      Begin SimpleCombo.Combo comboCSLL 
         Height          =   315
         Left            =   6960
         TabIndex        =   14
         Top             =   2880
         Width           =   1185
         _ExtentX        =   2090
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
      Begin SimpleCombo.Combo comboConfins 
         Height          =   315
         Left            =   5400
         TabIndex        =   13
         Top             =   2880
         Width           =   1185
         _ExtentX        =   2090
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
      Begin SimpleCombo.Combo comboPIS 
         Height          =   315
         Left            =   3840
         TabIndex        =   12
         Top             =   2880
         Width           =   1185
         _ExtentX        =   2090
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
      Begin SimpleCombo.Combo comboISS 
         Height          =   315
         Left            =   2160
         TabIndex        =   11
         Top             =   2880
         Width           =   1305
         _ExtentX        =   2302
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
      Begin SimpleCombo.Combo comboServico 
         Height          =   315
         Left            =   2880
         TabIndex        =   6
         ToolTipText     =   "Tipo de Serviço"
         Top             =   1680
         Width           =   2295
         _ExtentX        =   4048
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
      Begin SimpleCombo.Combo comboRevenda 
         Height          =   315
         Left            =   480
         TabIndex        =   5
         ToolTipText     =   "Tipo de revenda"
         Top             =   1680
         Width           =   2055
         _ExtentX        =   3625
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
      Begin SimpleCombo.Combo comboImportacao 
         Height          =   315
         Left            =   7320
         TabIndex        =   4
         ToolTipText     =   "Tipo de Importação"
         Top             =   1080
         Width           =   2295
         _ExtentX        =   4048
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
      Begin VB.TextBox txtAliquotaReducaoICMS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   5160
         MaxLength       =   12
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         ToolTipText     =   "Valor da aliquota de redução"
         Top             =   1080
         Width           =   2175
      End
      Begin VB.TextBox txtIDConfiguracao 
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
         Left            =   8280
         Locked          =   -1  'True
         MaxLength       =   40
         TabIndex        =   20
         Top             =   120
         Visible         =   0   'False
         Width           =   1095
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
         Left            =   5640
         MaxLength       =   20
         TabIndex        =   19
         Top             =   120
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   255
         Left            =   7080
         ScaleHeight     =   195
         ScaleWidth      =   915
         TabIndex        =   18
         Top             =   120
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox txtBaseReducaoICMS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   2880
         MaxLength       =   12
         ScrollBars      =   2  'Vertical
         TabIndex        =   2
         ToolTipText     =   "Valor da base de redução."
         Top             =   1080
         Width           =   2295
      End
      Begin MSComctlLib.ListView ListViewConfiguracaoImposto 
         Height          =   2535
         Left            =   480
         TabIndex        =   16
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   3240
         Width           =   9495
         _ExtentX        =   16748
         _ExtentY        =   4471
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
         Appearance      =   1
         NumItems        =   0
      End
      Begin SimpleCombo.Combo comboICMS 
         Height          =   315
         Left            =   480
         TabIndex        =   1
         ToolTipText     =   "Tipo do ICMS"
         Top             =   1080
         Width           =   2055
         _ExtentX        =   3625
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
      Begin SimpleCombo.Combo comboProduto 
         Height          =   315
         Left            =   480
         TabIndex        =   0
         ToolTipText     =   "Produto que deve ser configurado com impostos..."
         Top             =   480
         Width           =   8775
         _ExtentX        =   15478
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
      Begin SimpleCombo.Combo comboIPI 
         Height          =   315
         Left            =   480
         TabIndex        =   7
         ToolTipText     =   "Tipo de IPI"
         Top             =   2280
         Width           =   2055
         _ExtentX        =   3625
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
      Begin SimpleCombo.Combo comboIRRF 
         Height          =   315
         Left            =   480
         TabIndex        =   10
         Top             =   2880
         Width           =   1305
         _ExtentX        =   2302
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
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "IRRF:"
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
         Height          =   360
         Index           =   10
         Left            =   480
         TabIndex        =   49
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   2640
         Width           =   600
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "IPI:"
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
         Left            =   480
         TabIndex        =   48
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   2040
         Width           =   270
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "INSS:"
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
         Index           =   15
         Left            =   8520
         TabIndex        =   34
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   2640
         Width           =   510
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "CSLL:"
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
         Index           =   14
         Left            =   6960
         TabIndex        =   33
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   2640
         Width           =   525
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cofins:"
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
         Left            =   5400
         TabIndex        =   32
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   2640
         Width           =   705
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "PIS:"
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
         Left            =   3840
         TabIndex        =   31
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   2640
         Width           =   360
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "ISS:"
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
         Left            =   2280
         TabIndex        =   30
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   2640
         Width           =   360
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Aliquota de Redução IPI:"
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
         Left            =   5160
         TabIndex        =   29
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   2040
         Width           =   2220
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Base de Redução IPI:"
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
         Left            =   2880
         TabIndex        =   28
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   2040
         Width           =   1965
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Serviço:"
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
         Left            =   2880
         TabIndex        =   27
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   1440
         Width           =   735
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Revenda:"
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
         Left            =   480
         TabIndex        =   26
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   1440
         Width           =   885
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Importação:"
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
         Left            =   7320
         TabIndex        =   25
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   840
         Width           =   1065
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Aliquota de Redução :"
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
         Left            =   5160
         TabIndex        =   24
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   840
         Width           =   1995
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Base de Redução:"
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
         Left            =   2880
         TabIndex        =   23
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   840
         Width           =   1695
      End
      Begin VB.Label labTitulo 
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
         Left            =   480
         TabIndex        =   22
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   240
         Width           =   750
      End
      Begin VB.Image Image1 
         Height          =   240
         Left            =   9960
         Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":2A7CA
         Top             =   240
         Width           =   240
      End
      Begin VB.Label labTitulo 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "ICMS:"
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
         Left            =   480
         TabIndex        =   21
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   840
         Width           =   525
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   61
      Top             =   0
      Width           =   11565
      _ExtentX        =   20399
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
      Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":2C8F4
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   0
      Left            =   10920
      TabIndex        =   63
      ToolTipText     =   "Ajuda. Informações sobre o cadatro de Cliente."
      Top             =   6840
      Width           =   615
      VariousPropertyBits=   19
      PicturePosition =   327683
      Size            =   "1085;661"
      Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":34EB6
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   9360
      TabIndex        =   62
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   6840
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      Picture         =   "Faturamento_ConfiguracaoDosImpostos.frx":36BC0
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   11520
      Y1              =   6840
      Y2              =   6840
   End
End
Attribute VB_Name = "FaturamentoConfiguracaoDosImpostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstConfiguracaoImposto As New ADODB.Recordset
Dim SqlViewConfiguracaoImposto As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiConfiguracaoImpostoID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SToKeyPress()
          Select Case Screen.ActiveControl.Name
                 Case "comboProduto": CommandButtonTable(0).Value = True
                 Case "comboICMS": CommandButtonTable(1).Value = True
                 Case "comboImportacao": CommandButtonTable(2).Value = True
                 Case "comboRevenda": CommandButtonTable(3).Value = True
                 Case "comboServico": CommandButtonTable(4).Value = True
                 Case "comboIPI": CommandButtonTable(5).Value = True
                 Case "comboIRRF": CommandButtonTable(6).Value = True
                 Case "comboISS": CommandButtonTable(7).Value = True
                 Case "comboPIS": CommandButtonTable(8).Value = True
                 Case "comboConfins": CommandButtonTable(9).Value = True
                 Case "comboCSLL": CommandButtonTable(10).Value = True
                 Case "comboINSS": CommandButtonTable(11).Value = True
          End Select
End Sub

Private Sub SToCadaster()
        Select Case Screen.ActiveControl.Name
               Case "comboProduto": CommandButtonCadaster(0).Value = True
        End Select
End Sub

Private Function FConfiguracao(argFields As String) As Boolean
        Dim Flag As Boolean
        Dim strAtencao As String
        Dim strSolucao As String
        Let Flag = True
        
        Let strAtencao = argFields & " não foi informado"
        Let strSolucao = "Informe o " & argFields & " que deseja configurar."
        Select Case argFields
               Case "Produto"
                    If comboProduto.ID = 0 Then
                       S_ErroBox strAtencao, strSolucao, "Validação de campos."
                       Flag = False
                    End If
               Case "ICMS"
                    If comboICMS.ID = 0 Then
                       S_ErroBox strAtencao, strSolucao, "Validação de campos."
                       Flag = False
                    End If
               Case "Importacao"
                    If comboImportacao.ID = 0 Then
                       S_ErroBox strAtencao, strSolucao, "Validação de campos."
                       Flag = False
                    End If
               Case "Revenda"
                    If comboRevenda.ID = 0 Then
                       S_ErroBox strAtencao, strSolucao, "Validação de campos."
                       Flag = False
                    End If
               Case "Servico"
                    If comboServico.ID = 0 Then
                       S_ErroBox strAtencao, strSolucao, "Validação de campos."
                       Flag = False
                    End If
               Case "IPI"
                    If comboIPI.ID = 0 Then
                       S_ErroBox strAtencao, strSolucao, "Validação de campos."
                       Flag = False
                    End If
               Case "IRRF"
                    If comboIRRF.ID = 0 Then
                       S_ErroBox strAtencao, strSolucao, "Validação de campos."
                       Flag = False
                    End If
               Case "ISS"
                    If comboISS.ID = 0 Then
                       S_ErroBox strAtencao, strSolucao, "Validação de campos."
                       Flag = False
                    End If
               Case "PIS"
                    If comboPIS.ID = 0 Then
                       S_ErroBox strAtencao, strSolucao, "Validação de campos."
                       Flag = False
                    End If
               Case "Confins"
                    If comboConfins.ID = 0 Then
                       S_ErroBox strAtencao, strSolucao, "Validação de campos."
                       Flag = False
                    End If
               Case "CSLL"
                    If comboCSLL.ID = 0 Then
                       S_ErroBox strAtencao, strSolucao, "Validação de campos."
                       Flag = False
                    End If
               Case "INSS"
                    If comboINSS.ID = 0 Then
                       S_ErroBox strAtencao, strSolucao, "Validação de campos."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case argFields
                  Case "Produto": comboProduto.SetFocus
                  Case "ICMS": comboICMS.SetFocus
                  Case "Importacao": comboImportacao.SetFocus
                  Case "Revenda": comboRevenda.SetFocus
                  Case "Servico": comboServico.SetFocus
                  Case "IPI": comboIPI.SetFocus
                  Case "IRRF": comboIRRF.SetFocus
                  Case "ISS": comboISS.SetFocus
                  Case "PIS": comboPIS.SetFocus
                  Case "Confins": comboConfins.SetFocus
                  Case "CSLL": comboCSLL.SetFocus
                  Case "INSS": comboINSS.SetFocus
           End Select
        End If
        
        FConfiguracao = Flag
End Function

Private Sub SCombo()
        S_Message "Carregando produto"
                  Dim rstReajuste As New ADODB.Recordset
                  Dim CmdProdutos As New ADODB.Command
                  
                  Set CmdProdutos.ActiveConnection = CnnConexao
                      CmdProdutos.CommandText = IIf(IniToShowComboCode, "SPReturn_VendasCadastroProdutos_Code", "SPReturn_VendasCadastroProdutos")
                  Set rstReajuste = CmdProdutos.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstReajuste
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboProduto.DataArray = .GetRows(.RecordCount)
                       End If
                  End With
                  
        S_Message "Carregando Impostos - ALL"
                  Dim rstImpostos As New ADODB.Recordset
                  Dim cmdImpostos As New ADODB.Command
                  
                  Set cmdImpostos.ActiveConnection = CnnConexao
                      cmdImpostos.CommandText = "SPSystem_ReturnTipoDeImpostosALL"
                  Set rstImpostos = cmdImpostos.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstImpostos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboICMS.DataArray = .GetRows(.RecordCount)
                          comboICMS.ID = 1
                          
                          .MoveLast: .MoveFirst
                          comboImportacao.DataArray = .GetRows(.RecordCount)
                          comboImportacao.ID = 1
                          
                          .MoveLast: .MoveFirst
                          comboIPI.DataArray = .GetRows(.RecordCount)
                          comboIPI.ID = 1
                       End If
                       .Close
                       Set rstImpostos = Nothing
                       Set cmdImpostos = Nothing
                  End With
                  
        S_Message "Carregando Impostos"
                  Set cmdImpostos.ActiveConnection = CnnConexao
                      cmdImpostos.CommandText = "SPSystem_ReturnTipoDeImpostos"
                  Set rstImpostos = cmdImpostos.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstImpostos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboIRRF.DataArray = .GetRows(.RecordCount)
                          comboIRRF.ID = 1
                          
                          .MoveLast: .MoveFirst
                          comboISS.DataArray = .GetRows(.RecordCount)
                          comboISS.ID = 1
                          
                          .MoveLast: .MoveFirst
                          comboPIS.DataArray = .GetRows(.RecordCount)
                          comboPIS.ID = 1
                          
                          .MoveLast: .MoveFirst
                          comboConfins.DataArray = .GetRows(.RecordCount)
                          comboConfins.ID = 1
                          
                          .MoveLast: .MoveFirst
                          comboCSLL.DataArray = .GetRows(.RecordCount)
                          comboCSLL.ID = 1
                          
                          .MoveLast: .MoveFirst
                          comboINSS.DataArray = .GetRows(.RecordCount)
                          comboINSS.ID = 1
                       End If
                       .Close
                       Set rstImpostos = Nothing
                       Set cmdImpostos = Nothing
                  End With
                  
        S_Message "Carregando Sim/Não"
                  Dim rstSimNao As New ADODB.Recordset
                  Dim SqlSimNao As String
                  
                  Let SqlSimNao = "SystemTabelaCbo_SimNao"
                  Set rstSimNao = CreateObject("ADODB.RecordSet")
                  Set rstSimNao.ActiveConnection = CnnConexao
                  rstSimNao.Open SqlSimNao, , adOpenForwardOnly, adLockReadOnly
                  With rstSimNao
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboRevenda.DataArray = .GetRows(.RecordCount)
                          comboRevenda.ID = 2
                          
                          .MoveLast: .MoveFirst
                          comboServico.DataArray = .GetRows(.RecordCount)
                          comboServico.ID = 2
                       End If
                       .Close
                       Set rstSimNao = Nothing
                  End With
         S_EndOFMessage
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstConfiguracaoImposto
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
          S_Reports "rptFaturamentoConfiguracoesDeImpostos.rpt", "Faturamento_ConfiguracaoDeImpostos", cOpcaoDireta, IIf(Trim(txtIDConfiguracao.Text) = vbNullString, 0, txtIDConfiguracao.Text)
          S_EndOFMessage
End Sub

Private Sub SViewConfiguracaoImposto()
        Dim Criterio As String
        
        Let Criterio = "ID_Impostos=" & Trim(Mid((ListViewConfiguracaoImposto.SelectedItem.Key), 4, Len(ListViewConfiguracaoImposto.SelectedItem.Key) - 3))
        
        With rstConfiguracaoImposto
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SListViewConfiguracaoImposto()
        S_Message "Carregando Consulta..."
                  Dim rstListViewConfiguracaoImposto As New ADODB.Recordset
                  Dim CmdListViewConfiguracaoImposto As New ADODB.Command
                  Dim SqlViewListViewConfiguracaoImposto As String
                  
                  Set CmdListViewConfiguracaoImposto.ActiveConnection = CnnConexao
                      CmdListViewConfiguracaoImposto.CommandText = "SPFaturamento_ListViewConfiguracaoDeImpostos"
                  Set rstListViewConfiguracaoImposto = CmdListViewConfiguracaoImposto.Execute(, Array(EmpresaID), adCmdStoredProc)
                 
        S_Message "Cria o cabecalho..."
                    With ListViewConfiguracaoImposto
                         .ColumnHeaders.Clear
                         .ListItems.Clear
                         .ColumnHeaders.Add , , "ID", 0
                         .ColumnHeaders.Add , , "Código", 1000, lvwColumnLeft
                         .ColumnHeaders.Add , , "ICMS", 1000, lvwColumnCenter
                         .ColumnHeaders.Add , , "Importação", 1000, lvwColumnCenter
                         .ColumnHeaders.Add , , "IPI", 1000, lvwColumnCenter
                         .ColumnHeaders.Add , , "Revenda", 1000, lvwColumnCenter
                         .ColumnHeaders.Add , , "Serviço", 1000, lvwColumnCenter
                         .ColumnHeaders.Add , , "IRRF", 1000, lvwColumnCenter
                         .ColumnHeaders.Add , , "ISS", 1000, lvwColumnCenter
                         .ColumnHeaders.Add , , "PIS", 1000, lvwColumnCenter
                         .ColumnHeaders.Add , , "Cofins", 1000, lvwColumnCenter
                         .ColumnHeaders.Add , , "CSLL", 1000, lvwColumnCenter
                         .ColumnHeaders.Add , , "INSS", 1000, lvwColumnCenter
                     End With
                     
        S_Message "Carga de registro..."
                  With rstListViewConfiguracaoImposto
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiConfiguracaoImpostoID = ListViewConfiguracaoImposto.ListItems.Add(, "ID" & Str(!ID_Impostos), !ID_Impostos)
                                   LiConfiguracaoImpostoID.SubItems(1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                   LiConfiguracaoImpostoID.SubItems(2) = IIf(IsNull(!Icms), vbNullString, !Icms)
                                   LiConfiguracaoImpostoID.SubItems(3) = IIf(IsNull(!Importacao), vbNullString, !Importacao)
                                   LiConfiguracaoImpostoID.SubItems(4) = IIf(IsNull(!IPI), vbNullString, !IPI)
                                   LiConfiguracaoImpostoID.SubItems(5) = IIf(IsNull(!Revenda), vbNullString, !Revenda)
                                   LiConfiguracaoImpostoID.SubItems(6) = IIf(IsNull(!Servico), vbNullString, !Servico)
                                   LiConfiguracaoImpostoID.SubItems(7) = IIf(IsNull(!IRRF), vbNullString, !IRRF)
                                   LiConfiguracaoImpostoID.SubItems(8) = IIf(IsNull(!ISS), vbNullString, !ISS)
                                   LiConfiguracaoImpostoID.SubItems(9) = IIf(IsNull(!PIS), vbNullString, !PIS)
                                   LiConfiguracaoImpostoID.SubItems(10) = IIf(IsNull(!Cofins), vbNullString, !Cofins)
                                   LiConfiguracaoImpostoID.SubItems(11) = IIf(IsNull(!CSLL), vbNullString, !CSLL)
                                   LiConfiguracaoImpostoID.SubItems(12) = IIf(IsNull(!INSS), vbNullString, !INSS)
                                   
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewConfiguracaoImposto.Close
        Set rstListViewConfiguracaoImposto = Nothing
        S_ListViewColor Me, ListViewConfiguracaoImposto, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstConfiguracaoImposto, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstConfiguracaoImposto, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstConfiguracaoImposto, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstConfiguracaoImposto, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Faturamento_ConfiguracaoDeImpostos|ID_Impostos/ID_Produto|ID_Impostos/ID_Produto|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToExclude
        End If

        If Trim(txtIDConfiguracao.Text) = vbNullString Then
           S_ErroBox "Sem Configuração ativa...", "Para poder excluir é necessário que a Configuração esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If
                    
        If MsgBox("Deseja realmente Excluir este ConfiguracaoImposto?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
                    
        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Faturamento_ConfiguracaoDeImpostos", txtIDConfiguracao.Text, "Impostos") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                     rstConfiguracaoImposto.Requery
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewConfiguracaoImposto
                    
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
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        S_Message "Consistindo dados para gravação..."
                    If Not FConfiguracao("Produto") Then GoTo GoSToSave
                    If Not FConfiguracao("ICMS") Then GoTo GoSToSave
                    If Not FConfiguracao("Importacao") Then GoTo GoSToSave
                    If Not FConfiguracao("Revenda") Then GoTo GoSToSave
                    If Not FConfiguracao("Servico") Then GoTo GoSToSave
                    If Not FConfiguracao("IPI") Then GoTo GoSToSave
                    If Not FConfiguracao("IRRF") Then GoTo GoSToSave
                    If Not FConfiguracao("ISS") Then GoTo GoSToSave
                    If Not FConfiguracao("PIS") Then GoTo GoSToSave
                    If Not FConfiguracao("Confins") Then GoTo GoSToSave
                    If Not FConfiguracao("CSLL") Then GoTo GoSToSave
                    If Not FConfiguracao("INSS") Then GoTo GoSToSave
                    
        S_Message "Gravando..."
                    With rstConfiguracaoImposto
                           If Trim(txtIDConfiguracao.Text) = vbNullString Then
                              .AddNew
                           Else
                              .Find "ID_Impostos=" & txtIDConfiguracao.Text, , adSearchBackward
                              If Not rstConfiguracaoImposto.EOF Then
                                 If MsgBox("Configuração de Imposto já existe, Deseja altero-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                              Else
                                 .AddNew
                              End If
                           End If
                    
                           !ID_Empresa = EmpresaID
                           !ID_Produto = comboProduto.ID
                           !ID_ICMS = comboICMS.ID
                           !ValorBaseReducaoICMS = CDbl(IIf(Trim(txtBaseReducaoICMS.Text) = vbNullString, "0", txtBaseReducaoICMS.Text))
                           !ValorAliquotaReducaoICMS = CDbl(IIf(Trim(txtAliquotaReducaoICMS.Text) = vbNullString, "0", txtAliquotaReducaoICMS.Text))
                           !ID_Importacao = comboImportacao.ID
                           !ID_Revenda = comboRevenda.ID
                           !ID_Servico = comboServico.ID
                           !ID_IPI = comboIPI.ID
                           !ValorBaseReducaoIPI = CDbl(IIf(Trim(txtBaseReducaoIPI.Text) = vbNullString, "0", txtBaseReducaoICMS.Text))
                           !ValorAliquotaReducaoIPI = CDbl(IIf(Trim(txtAliquotaReducaoIPI.Text) = vbNullString, "0", txtAliquotaReducaoICMS.Text))
                           !ID_IRRF = comboIRRF.ID
                           !ID_ISS = comboISS.ID
                           !ID_PIS = comboPIS.ID
                           !ID_Cofins = comboConfins.ID
                           !ID_CSLL = comboCSLL.ID
                           !ID_INSS = comboINSS.ID
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                            
                            SPosicionamento
                   End With
                   
        SListViewConfiguracaoImposto
        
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
           On Error GoTo 0
        Else
           On Error GoTo errGoSToNew
        End If
        
        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                             If TypeOf Controles Is Combo Then Controles.ID = 0
                        Next
                        comboProduto.SetFocus
        
        S_LockButton Me, False
        Let pRecordCountActual = rstConfiguracaoImposto.RecordCount
        S_ShotCutKeyBaseboard rstConfiguracaoImposto.AbsolutePosition, rstConfiguracaoImposto.RecordCount, Me
        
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
              On Error GoTo 0
           Else
              On Error GoTo errGoSToLoad
           End If
        
        SToNew
        
        With rstConfiguracaoImposto
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
                        txtIDConfiguracao.Text = !ID_Impostos
                        comboProduto.ID = !ID_Produto
                        comboICMS.ID = !ID_ICMS
                        txtBaseReducaoICMS.Text = IIf(IsNull(!ValorBaseReducaoICMS), 0, !ValorBaseReducaoICMS)
                        txtAliquotaReducaoICMS.Text = IIf(IsNull(!ValorBaseReducaoICMS), 0, !ValorBaseReducaoICMS)
                        comboImportacao.ID = !ID_Importacao
                        comboRevenda.ID = !ID_Revenda
                        comboServico.ID = !ID_Servico
                        comboIPI.ID = !ID_IPI
                        txtBaseReducaoIPI.Text = IIf(IsNull(!ValorBaseReducaoIPI), 0, !ValorBaseReducaoIPI)
                        txtAliquotaReducaoIPI.Text = IIf(IsNull(!ValorAliquotaReducaoIPI), 0, !ValorAliquotaReducaoIPI)
                        comboIRRF.ID = !ID_IRRF
                        comboISS.ID = !ID_ISS
                        comboPIS.ID = !ID_PIS
                        comboConfins.ID = !ID_Cofins
                        comboCSLL.ID = !ID_CSLL
                        comboINSS.ID = !ID_INSS
                               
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

Private Sub comboConfins_GotFocus()
        S_LockButton Me, True
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboConfins_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FConfiguracao("Confins") Then comboCSLL.SetFocus
        End If
End Sub

Private Sub comboCSLL_GotFocus()
        S_LockButton Me, True
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboCSLL_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FConfiguracao("CSLL") Then comboINSS.SetFocus
        End If
End Sub

Private Sub comboICMS_GotFocus()
        S_LockButton Me, True
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboICMS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FConfiguracao("ICMS") Then txtBaseReducaoICMS.SetFocus
        End If
End Sub

Private Sub comboImportacao_GotFocus()
        S_LockButton Me, True
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboImportacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FConfiguracao("Importacao") Then comboRevenda.SetFocus
        End If
End Sub

Private Sub comboINSS_GotFocus()
        S_LockButton Me, True
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboINSS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FConfiguracao("INSS") Then
              If IniRegisterFieldLast Then SToSave
           End If
        End If
End Sub

Private Sub comboIPI_GotFocus()
        S_LockButton Me, True
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboIPI_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FConfiguracao("IPI") Then txtBaseReducaoIPI.SetFocus
        End If
End Sub

Private Sub comboIRRF_GotFocus()
        S_LockButton Me, True
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboIRRF_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FConfiguracao("IRRF") Then comboISS.SetFocus
        End If
End Sub

Private Sub comboISS_GotFocus()
        S_LockButton Me, True
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboISS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FConfiguracao("ISS") Then comboPIS.SetFocus
        End If
End Sub

Private Sub comboPIS_GotFocus()
        S_LockButton Me, True
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboPIS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FConfiguracao("PIS") Then comboConfins.SetFocus
        End If
End Sub

Private Sub comboProduto_GotFocus()
        S_LockButton Me, True
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboProduto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FConfiguracao("Produto") Then comboICMS.SetFocus
        End If
End Sub

Private Sub comboRevenda_GotFocus()
        S_LockButton Me, True
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
        Me.Caption = VersaoWin & " " & comboProduto.Text
End Sub

Private Sub comboRevenda_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FConfiguracao("Revenda") Then comboServico.SetFocus
        End If
End Sub

Private Sub comboServico_GotFocus()
        S_LockButton Me, True
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboServico_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FConfiguracao("Servico") Then comboIPI.SetFocus
        End If
End Sub

Private Sub CommandButtonCadaster_Click(Index As Integer)
        Select Case Index
               Case 0
                    If comboProduto.ID > 0 Then
                       VendasProdutos.txtAutomatico.Text = comboProduto.ID
                    Else
                       VendasProdutos.Show
                    End If
        End Select
End Sub

Private Sub CommandButtonTable_Click(Index As Integer)
        With ToolsSensitiveSearch
             Select Case Index
                    Case 0 'Produto
                        .PassVarWhoParameters = "Vendas_CadastroProdutos|ID_Produto/Codigo/DescricaoResumida|ID_Produto/Codigo/DescricaoResumida|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "Produto"
                    Case 1 'icms
                        .PassVarWhoParameters = "SystemTabelaCbo_TiposDeImpostos|ID_TipoImpostos/Descricao|ID_TipoImpostos/Descricao|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "icms"
                    Case 2 'importacao
                        .PassVarWhoParameters = "SystemTabelaCbo_TiposDeImpostos|ID_TipoImpostos/Descricao|ID_TipoImpostos/Descricao|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "importacao"
                    Case 3 'revenda
                        .PassVarWhoParameters = "SystemTabelaCbo_SimNao|ID_SimNao/Descricao|ID_SimNao/Descricao|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "revenda"
                    Case 4 'Servico
                        .PassVarWhoParameters = "SystemTabelaCbo_SimNao|ID_SimNao/Descricao|ID_SimNao/Descricao|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "Servico"
                    Case 5 'IPI
                        .PassVarWhoParameters = "SystemTabelaCbo_TiposDeImpostos|ID_TipoImpostos/Descricao|ID_TipoImpostos/Descricao|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "IPI"
                    Case 6 'irrf
                        .PassVarWhoParameters = "SystemTabelaCbo_TiposDeImpostos|ID_TipoImpostos/Descricao|ID_TipoImpostos/Descricao|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "irrf"
                    Case 7 'iss
                        .PassVarWhoParameters = "SystemTabelaCbo_TiposDeImpostos|ID_TipoImpostos/Descricao|ID_TipoImpostos/Descricao|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "iss"
                    Case 8 'pis
                        .PassVarWhoParameters = "SystemTabelaCbo_TiposDeImpostos|ID_TipoImpostos/Descricao|ID_TipoImpostos/Descricao|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "pis"
                    Case 9 'cofins
                        .PassVarWhoParameters = "SystemTabelaCbo_TiposDeImpostos|ID_TipoImpostos/Descricao|ID_TipoImpostos/Descricao|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "cofins"
                    Case 10 'csll
                        .PassVarWhoParameters = "SystemTabelaCbo_TiposDeImpostos|ID_TipoImpostos/Descricao|ID_TipoImpostos/Descricao|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "csll"
                    Case 11 'inss
                        .PassVarWhoParameters = "SystemTabelaCbo_TiposDeImpostos|ID_TipoImpostos/Descricao|ID_TipoImpostos/Descricao|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "inss"
            End Select
            .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniToShowShortcutKeyboardKeys Then
           Select Case KeyCode
                  Case vbKeyF2: SToCadaster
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
                              Case 0: comboProduto.SetFocus
                              Case 1: ListViewConfiguracaoImposto.SetFocus
                              Case Else
                                      Let CountControl = 0
                                      comboProduto.SetFocus
                       End Select
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoForm_Load
        End If
        
        S_Message "Acionando Janela de Configurações..."
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  HBSLoc.Menu_Empresas.Enabled = False
                  S_Windows Me, "Tabela de Configuração de Impostos.", "Configuração de Impostos", False, True
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Faturamento_ConfiguracaoDeImpostos") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewConfiguracaoImposto = "Select * " & _
                                                   "From Faturamento_ConfiguracaoDeImpostos " & _
                                                   "Where ((Faturamento_ConfiguracaoDeImpostos.FlagExclusao)=False)"
                                            
        S_Message "Abrindo banco de dados..."
                  Set rstConfiguracaoImposto = CreateObject("ADODB.RecordSet")
                  Set rstConfiguracaoImposto.ActiveConnection = CnnConexao
                  rstConfiguracaoImposto.Open SqlViewConfiguracaoImposto, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  S_ShotCutKeyBaseboard rstConfiguracaoImposto.AbsolutePosition, rstConfiguracaoImposto.RecordCount, Me
                  Let pRecordCountActual = rstConfiguracaoImposto.RecordCount
                  SListViewConfiguracaoImposto
        
        S_Message "Posicionamento de registro..."
                  SCombo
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
        On Error Resume Next
        
        rstConfiguracaoImposto.Close
        Set rstConfiguracaoImposto = Nothing
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewConfiguracaoImposto_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewConfiguracaoImposto, ColumnHeader.Index - 1
End Sub

Private Sub ListViewConfiguracaoImposto_DblClick()
        SViewConfiguracaoImposto
End Sub

Private Sub ListViewConfiguracaoImposto_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewConfiguracaoImposto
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

Private Sub txtAliquotaReducaoICMS_Change()
        S_LockButton Me, True
End Sub

Private Sub txtAliquotaReducaoICMS_GotFocus()
        With txtAliquotaReducaoICMS
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtAliquotaReducaoICMS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comboImportacao.SetFocus
End Sub

Private Sub txtAliquotaReducaoICMS_LostFocus()
        With txtAliquotaReducaoICMS
             .BackColor = IniColorLostFocus
             If Trim(.Text) = vbNullString Then .Text = "0"
        End With
End Sub

Private Sub txtAliquotaReducaoIPI_Change()
        S_LockButton Me, True
End Sub

Private Sub txtAliquotaReducaoIPI_GotFocus()
        With txtAliquotaReducaoIPI
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtAliquotaReducaoIPI_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comboIRRF.SetFocus
End Sub

Private Sub txtAliquotaReducaoIPI_LostFocus()
        With txtAliquotaReducaoIPI
             .BackColor = IniColorLostFocus
             If Trim(.Text) = vbNullString Then .Text = "0"
        End With
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do ConfiguracaoImposto..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstConfiguracaoImposto
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_Impostos=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If
                    
        S_EndOFMessage
End Sub

Private Sub txtBaseReducaoICMS_Change()
        S_LockButton Me, True
End Sub

Private Sub txtBaseReducaoICMS_GotFocus()
        With txtBaseReducaoICMS
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtBaseReducaoICMS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtAliquotaReducaoICMS.SetFocus
End Sub

Private Sub txtBaseReducaoICMS_LostFocus()
        With txtBaseReducaoICMS
             .BackColor = IniColorLostFocus
             If Trim(.Text) = vbNullString Then .Text = "0"
        End With
End Sub

Private Sub txtBaseReducaoIPI_Change()
        S_LockButton Me, True
End Sub

Private Sub txtBaseReducaoIPI_GotFocus()
        With txtBaseReducaoIPI
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtBaseReducaoIPI_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtAliquotaReducaoIPI.SetFocus
End Sub

Private Sub txtBaseReducaoIPI_LostFocus()
        With txtBaseReducaoIPI
             .BackColor = IniColorLostFocus
             If Trim(.Text) = vbNullString Then .Text = "0"
        End With
End Sub
