VERSION 5.00
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FaturamentoSerieNF 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Série da Nota Fiscal"
   ClientHeight    =   6060
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8970
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6060
   ScaleWidth      =   8970
   Begin VB.Frame FrameCFOP 
      Height          =   4815
      Index           =   0
      Left            =   40
      TabIndex        =   10
      Top             =   840
      Width           =   8895
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   300
         Index           =   0
         Left            =   8040
         Picture         =   "Faturamento_SerieNotaFiscal.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   1680
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   300
         Index           =   1
         Left            =   8040
         Picture         =   "Faturamento_SerieNotaFiscal.frx":23D2
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   2040
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   2
         Left            =   8040
         Picture         =   "Faturamento_SerieNotaFiscal.frx":47A4
         Style           =   1  'Graphical
         TabIndex        =   27
         Top             =   2400
         Width           =   375
      End
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   2
         Left            =   7680
         Picture         =   "Faturamento_SerieNotaFiscal.frx":6B76
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   2400
         Width           =   375
      End
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   7680
         Picture         =   "Faturamento_SerieNotaFiscal.frx":8870
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   2040
         Width           =   375
      End
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   7680
         Picture         =   "Faturamento_SerieNotaFiscal.frx":A56A
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   1680
         Width           =   375
      End
      Begin VB.CheckBox chkSerie 
         Caption         =   "Imprimir nota já impressa ?"
         Height          =   195
         Left            =   4440
         TabIndex        =   5
         Top             =   1373
         Width           =   2535
      End
      Begin VB.TextBox txtUltimaNFImpressa 
         BackColor       =   &H00F0F0F0&
         Height          =   300
         Left            =   3120
         MaxLength       =   30
         TabIndex        =   4
         ToolTipText     =   "Informe a descrição resumida do CFOP."
         Top             =   1320
         Width           =   1095
      End
      Begin SimpleCombo.Combo comboModeloNF 
         Height          =   315
         Left            =   3120
         TabIndex        =   8
         Top             =   2400
         Width           =   4575
         _ExtentX        =   8070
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
      Begin SimpleCombo.Combo comboDuplicataServico 
         Height          =   315
         Left            =   3120
         TabIndex        =   7
         Top             =   2040
         Width           =   4575
         _ExtentX        =   8070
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
      Begin SimpleCombo.Combo comboDuplicataReceber 
         Height          =   315
         Left            =   3120
         TabIndex        =   6
         Top             =   1680
         Width           =   4575
         _ExtentX        =   8070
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
      Begin VB.TextBox txtDescricao 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   3120
         MaxLength       =   30
         TabIndex        =   1
         ToolTipText     =   "Informe a descrição resumida do CFOP."
         Top             =   600
         Width           =   5175
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   0
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   13
         Top             =   600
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
         Left            =   120
         MaxLength       =   20
         TabIndex        =   12
         Top             =   2160
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtCodigo 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   3120
         MaxLength       =   5
         TabIndex        =   0
         ToolTipText     =   "Informe o código do CFOP"
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtIDSerie 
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
         Left            =   0
         Locked          =   -1  'True
         MaxLength       =   40
         TabIndex        =   11
         Top             =   1680
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox txtUltimaNFGerada 
         BackColor       =   &H00F0F0F0&
         Height          =   300
         Left            =   3120
         MaxLength       =   30
         TabIndex        =   2
         ToolTipText     =   "Informe a descrição resumida do CFOP."
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox txtDataEmissao 
         BackColor       =   &H00F0F0F0&
         Height          =   300
         Left            =   6840
         MaxLength       =   30
         TabIndex        =   3
         ToolTipText     =   "Informe a descrição resumida do CFOP."
         Top             =   960
         Width           =   1455
      End
      Begin MSComctlLib.ListView ListViewSerieNF 
         Height          =   1935
         Left            =   3120
         TabIndex        =   9
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   2760
         Width           =   5295
         _ExtentX        =   9340
         _ExtentY        =   3413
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
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Última nota Impressa:"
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
         Left            =   1155
         TabIndex        =   23
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   1350
         Width           =   1935
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Modelo da NF a Utilizar:"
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
         Left            =   945
         TabIndex        =   22
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   2430
         Width           =   2145
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Data da Emissão:"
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
         TabIndex        =   19
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   990
         Width           =   1605
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Última Nota Gerada:"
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
         Left            =   1260
         TabIndex        =   18
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   990
         Width           =   1830
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição:"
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
         Left            =   2115
         TabIndex        =   17
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   630
         Width           =   975
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   8280
         Picture         =   "Faturamento_SerieNotaFiscal.frx":C264
         Top             =   120
         Width           =   480
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Código da Série:"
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
         Left            =   1320
         TabIndex        =   16
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   270
         Width           =   1770
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Duplicata a Receber:"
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
         Left            =   1185
         TabIndex        =   15
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   1710
         Width           =   1905
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Duplicata de Serviço:"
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
         Left            =   1170
         TabIndex        =   14
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   2070
         Width           =   1920
      End
   End
   Begin MSComctlLib.ImageList imaMenuLocal 
      Left            =   8160
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   10
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_SerieNotaFiscal.frx":DA16
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_SerieNotaFiscal.frx":DE6A
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_SerieNotaFiscal.frx":14112
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_SerieNotaFiscal.frx":14566
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_SerieNotaFiscal.frx":166A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_SerieNotaFiscal.frx":16F7E
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_SerieNotaFiscal.frx":173D2
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_SerieNotaFiscal.frx":17826
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_SerieNotaFiscal.frx":17C7A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_SerieNotaFiscal.frx":180CE
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   20
      Top             =   0
      Width           =   8970
      _ExtentX        =   15822
      _ExtentY        =   1482
      ButtonWidth     =   1508
      ButtonHeight    =   1429
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaMenuLocal"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   13
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Primeira"
            Key             =   "keyFirst"
            Object.ToolTipText     =   "Navega para a primeira Condição de Pagamento.  [Page Up]"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPreviuos"
            Object.ToolTipText     =   "Navega para a Condição de Pagamento anterior.  [Home]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próxima"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para a próxima Condição de Pagamento.  [End]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Última"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para a última Condição de Pagamento.  [Page Down]"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem das Condições de Pagamento. [F4]."
            ImageIndex      =   10
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nas Condições de Pagamento.  [F5]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir uma Condição de Pagamento.   [F6]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar uma Condição de Pagamento.  [F7]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para uma nova Condição de Pagamento.  [F8]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair da (Tabela) Condição de Pagamento.  [ESC]"
            ImageIndex      =   1
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   21
      Top             =   5685
      Width           =   8970
      _ExtentX        =   15822
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Faturamento_SerieNotaFiscal.frx":1DCF2
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nas Condições de Pagamento.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Faturamento_SerieNotaFiscal.frx":1E5CE
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir uma Condição de Pagamento.  [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Faturamento_SerieNotaFiscal.frx":2070A
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar uma Condição de Pagamento.  [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Faturamento_SerieNotaFiscal.frx":20B5E
            Text            =   "F8_Incluir"
            TextSave        =   "F8_Incluir"
            Object.ToolTipText     =   "Limpar os campos para uma nova Condição de Pagamento.  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Faturamento_SerieNotaFiscal.frx":26E06
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair da (Tabela) Condições de Pagamento.  [ESC]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   4410
            MinWidth        =   4410
            Picture         =   "Faturamento_SerieNotaFiscal.frx":2725A
            Object.ToolTipText     =   "Condição de Pagamento atual. / Quantidade de Condições de Pagamento."
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "FaturamentoSerieNF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstSerieNF As New ADODB.Recordset
Dim SqlViewSerieNF As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiSerieNFID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SToReport()
          S_Reports "rptFAT_SerieNF.rpt", "Faturamento_SerieNF", cOpcaoDireta, IIf(Trim(txtIDSerie.Text) = vbNullString, 0, txtIDSerie.Text)
          S_EndOFMessage
End Sub

Private Sub SToKeyPress()
        Select Case Screen.ActiveControl.Name
               Case "comboDuplicataReceber": butTable(0).Value = True
               Case "comboDuplicataServico": butTable(1).Value = True
               Case "comboModeloNF": butTable(2).Value = True
        End Select
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstSerieNF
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

Private Sub SViewNFSerie()
        Dim Criterio As String

        With ListViewSerieNF
             Let Criterio = "ID_Serie=" & Trim(Mid((.SelectedItem.Key), 4, Len(.SelectedItem.Key) - 3))
        End With

        With rstSerieNF
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SListViewSerieNF()
        S_Message "Carregando Consulta..."
                  Dim rstListViewSerieNF As New ADODB.Recordset
                  Dim SqlViewListViewSerieNF As String

                  Let SqlViewListViewSerieNF = "SPFaturamento_ListViewSerieNF"
                  Set rstListViewSerieNF = CreateObject("ADODB.RecordSet")
                  Set rstListViewSerieNF.ActiveConnection = CnnConexao
                  rstListViewSerieNF.Open SqlViewListViewSerieNF, , adOpenForwardOnly, adLockReadOnly

        S_Message "Carga de registro..."
                  ListViewSerieNF.ListItems.Clear
                  With rstListViewSerieNF
                       S_ShotCutKey IniToShowBarOfShortcut, .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiSerieNFID = ListViewSerieNF.ListItems.Add(, "ID" & Str(!ID_Serie), !ID_Serie)
                                   LiSerieNFID.SubItems(1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                   LiSerieNFID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                   LiSerieNFID.SubItems(3) = IIf(IsNull(!UltimaNotaGerada), vbNullString, !UltimaNotaGerada)
                                   LiSerieNFID.SubItems(4) = IIf(IsNull(!UltimaNotaImpressa), vbNullString, !UltimaNotaImpressa)

                                   .MoveNext
                           Loop
                        End If
                   End With

        rstListViewSerieNF.Close
        Set rstListViewSerieNF = Nothing
        S_ListViewColor Me, ListViewSerieNF, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
         If F_MoveRegister(rstSerieNF, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
         If F_MoveRegister(rstSerieNF, MOVE_PREVIOUS, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToNextRegister()
         If F_MoveRegister(rstSerieNF, MOVE_NEXT, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToLastRegister()
         If F_MoveRegister(rstSerieNF, MOVE_LAST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
               .PassVarWhoParameters = "Faturamento_SerieNF|ID_Serie/Codigo/Descricao|ID_Serie/Código/Descrição|0|2"
               .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           ''on error GoTo 0
        Else
           ''on error GoTo errGoSToExclude
        End If

        If Trim(txtIDSerie.Text) = vbNullString Then
           S_ErroBox "Sem Série ativa...", "Para poder excluir é necessário que a Série esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If

        If MsgBox("Deseja realmente Excluir esta Série ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse

        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Faturamento_SerieNF", txtIDSerie.Text, "Serie") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                       MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewSerieNF

GoSToExcluse:
        S_EndOFMessage
        Exit Sub

errGoSToExclude:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToExclude", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           ''on error GoTo 0
        Else
           ''on error GoTo errGoSToSave
        End If

        S_Message "Consistindo  dados para gravação..."
                    If Not FSerie("Descricao") Then Exit Sub

        S_Message "Gravando..."
                    With rstSerieNF
                           If Trim(txtIDSerie.Text) = vbNullString Then
                               .AddNew
                           Else
                                .Find "ID_Serie=" & txtIDSerie.Text, , adSearchBackward
                                If Not .EOF Then
                                   If MsgBox("SérieP já existe, Deseja altera-la ?", _
                                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                                      "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                Else
                                    .AddNew
                                End If
                            End If
                            !ID_Empresa = EmpresaID
                            !Codigo = IIf(Trim(txtCodigo.Text) = vbNullString, Null, txtCodigo.Text)
                            !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                            !FlagImprimirNFImpressa = IIf(chkSerie.Value = 1, True, False)
                            !ID_DuplicataReceber = comboDuplicataReceber.ID
                            !ID_DuplicataServico = comboDuplicataServico.ID
                            !ID_ModeloNF = comboModeloNF.ID

                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update

                            SPosicionamento
                   End With

        SListViewSerieNF

        Let lSave = False: S_Buttom "IO", lSave, Me

GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToSave", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToNew()
        Dim Controles As Control

        If IniToEnvironmentTratamentoDeErros Then
           ''on error GoTo 0
        Else
           ''on error GoTo errGoSToNew
        End If

        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                             If TypeOf Controles Is Combo Then Controles.ID = 0
                             If TypeOf Controles Is CheckBox Then Controles.Value = 0
                        Next
                        txtCodigo.SetFocus

        Let lSave = False: S_Buttom "IO", lSave, Me
        Let pRecordCountActual = rstSerieNF.RecordCount
        S_ShotCutKey IniToShowBarOfShortcut, rstSerieNF.AbsolutePosition, rstSerieNF.RecordCount, Me

        S_EndOFMessage
        Exit Sub

errGoSToNew:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToNew", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToLoad()
           If IniToEnvironmentTratamentoDeErros Then
              ''on error GoTo 0
           Else
               ''on error GoTo errGoSToLoad
           End If

        SToNew

        With rstSerieNF
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad

               S_Message "Carregando do informação do banco de dados..."
                          txtIDSerie.Text = !ID_Serie
                          txtCodigo.Text = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                          txtDescricao.Text = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                          txtUltimaNFGerada.Text = IIf(IsNull(!UltimaNotaGerada), vbNullString, !UltimaNotaGerada)
                          txtDataEmissao.Text = Format(IIf(IsNull(!DataDaEmissao), vbNullString, !DataDaEmissao), cMaskDateFour)
                          txtUltimaNFImpressa.Text = IIf(IsNull(!UltimaNotaImpressa), vbNullString, !UltimaNotaImpressa)
                          chkSerie.Value = IIf(!FlagImprimirNFImpressa, 1, 0)
                          comboDuplicataReceber.ID = !ID_DuplicataReceber
                          comboDuplicataServico.ID = !ID_DuplicataServico
                          comboModeloNF.ID = !ID_ModeloNF

                          S_ShotCutKey IniToShowBarOfShortcut, .AbsolutePosition, .RecordCount, Me
        End With

GoSToLoad:
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Function FSerie(Aba As String)
        Dim Flag As Boolean
        Let Flag = True

        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "Codigo"
                    If Trim(txtCodigo.Text) = vbNullString Then
                       S_ErroBox "O código da Série não foi preenchido...", _
                                 "Informe o código do CFOP que deseja.", _
                                 "Validação de Campo - Código da Série."
                       Flag = False
                    End If
               Case "Descricao"
                    If Trim(txtDescricao.Text) = vbNullString Then
                       S_ErroBox "A Descrição não foi preenchida...", _
                                 "Informe uma Descrição.", _
                                 "Validação de Campo - Descrição."
                       Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case Aba
                  Case "Serie": txtCodigo.SetFocus
                  Case "Descricao": txtDescricao.SetFocus
           End Select
        End If

        FSerie = Flag
        S_EndOFMessage
End Function

Private Sub butTable_Click(Index As Integer)
        With ToolsSensitiveSearch
             Select Case Index
                    Case 0
                        .PassVarWhoParameters = "SystemTabelaCbo_TipoDeDocumento|ID_TipoDocumento/Descricao|ID_TipoDocumento/Descrição|0|2"
                        .PassVarWhoField = "comboDuplicataReceber"
                    Case 1
                        .PassVarWhoParameters = "SystemTabelaCbo_TipoDeDocumento|ID_TipoDocumento/Descricao|ID_TipoDocumento/Descrição|0|2"
                        .PassVarWhoField = "comboDuplicataServico"
                    Case 2
                        .PassVarWhoParameters = "Faturamento_ModeloNF|ID_Modelo/Codigo/Descricao|ID_Modelo/Código/Descrição|0|2"
                        .PassVarWhoField = "comboModeloNF"
              End Select
              .PassVarWhoForm = Me.Name
              .Show
        End With

        S_EndOFMessage
End Sub

Private Sub comboDuplicataReceber_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboDuplicataReceber_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            comboDuplicataServico.SetFocus
        End If
End Sub

Private Sub comboDuplicataServico_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboDuplicataServico_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           comboModeloNF.SetFocus
        End If
End Sub

Private Sub comboModeloNF_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboModeloNF_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then SToSave
        End If
End Sub

Private Sub CommandButtonCadaster_Click(Index As Integer)
        Select Case Index
               Case 0
               Case 1
               Case 2
                    If comboModeloNF.ID > 0 Then
                       FaturamentoModeloNF.txtAutomatico.Text = comboModeloNF.ID
                    Else
                       FaturamentoModeloNF.Show
                    End If
        End Select
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
                  Case vbKeyF3: SToKeyPress
                  Case vbKeyF4: SToReport
                  Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch
                  Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
                  Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
                  Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew
                  Case vbKeyHome: If Shift = 1 Then SToNextRegister
                  Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
                  Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
                  Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
                  Case vbKeyEscape: SToExit
                  Case vbKeyControl
                          Let CountControl = CountControl + 1
                          Select Case CountControl
                                    Case 0: txtCodigo.SetFocus
                                    Case 1: ListViewSerieNF.SetFocus
                                    Case Else
                                           Let CountControl = 0
                                           txtCodigo.SetFocus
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

        S_Message "Janela do Serie da Nota Fiscal."
                  Let VersaoWin = "V1.0.0.1 - Série da Nota Fiscal"
                  S_CenterFormsSon HBSLoc, Me, 800
                  If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                  Me.Caption = VersaoWin
                  Show

        S_Message "Configurar os botões"
                  With ToolBarMenu
                       .Buttons(1).Caption = "Primeiro": .Buttons(1).ToolTipText = "Navegar para a Primeirao Série. [Shift + PageUp]"
                       .Buttons(2).Caption = "Anterior": .Buttons(2).ToolTipText = "Navegar para a Série Anterior. [Shift + Home]"
                       .Buttons(3).Caption = "Próximo": .Buttons(3).ToolTipText = "Navegar para a Próxima Série. [Shift + End]"
                       .Buttons(4).Caption = "Último": .Buttons(4).ToolTipText = "Navegar para a Última Serie. [Shift + PageDown]"

                       .Buttons(6).Caption = "Relatório": .Buttons(6).ToolTipText = "Listagem de todos as Séries. [F4]"
                       .Buttons(8).Caption = "Pesquisa": .Buttons(8).ToolTipText = "Pesquisa Series. [F5]"
                       .Buttons(10).Caption = "Excluir": .Buttons(10).ToolTipText = "Excluir o Serie. [F6]"
                       .Buttons(11).Caption = "Gravar": .Buttons(11).ToolTipText = "Grava/Altera a Serie atual. [F7]"
                       .Buttons(12).Caption = "Novo": .Buttons(12).ToolTipText = "Limpa os campos para uma nova Série. [F8]"
                       .Buttons(13).Caption = "Sair": .Buttons(13).ToolTipText = "Sair do Cadastro de Série de Nota Fiscal. [Esc]"
                  End With

                  With StatusBarShotCut
                       .Panels(1).Text = "F5_Pesquisar": .Panels(1).ToolTipText = "Pesquisa Série."
                       .Panels(2).Text = "F6_Excluir": .Panels(2).ToolTipText = "Excluir Série."
                       .Panels(3).Text = "F7_Gravar": .Panels(3).ToolTipText = "Gravar/Alterar a Série atual."
                       .Panels(4).Text = "F8_Novo": .Panels(4).ToolTipText = "Limpa os campos para uma nova Série."
                       .Panels(5).Text = "Esc_Sair": .Panels(5).ToolTipText = "Sair do Cadastro da Série."
                       .Panels(6).ToolTipText = "Série atual. / Quantidade de Série."
                  End With

        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Faturamento_SerieNF") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabelaCbo_TipoDeDocumento") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SPFaturamento_CboModeloNF") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo Senteça de conexão..."
                    Let SqlViewSerieNF = "Select * " & _
                                          "From Faturamento_SerieNF " & _
                                          "Where ((Faturamento_SerieNF.FlagExclusao)=False) " & _
                                          "Order By Faturamento_SerieNF.Descricao"

        S_Message "Abrindo banco de dados..."
                  Set rstSerieNF = CreateObject("ADODB.RecordSet")
                  Set rstSerieNF.ActiveConnection = CnnConexao
                  rstSerieNF.Open SqlViewSerieNF, , adOpenKeyset, adCmdTable

        S_Message "Carregando combo..."
                  Dim rstComboDuplicatas As New ADODB.Recordset
                  Dim SqlViewDuplicatas As String

                  Let SqlViewDuplicatas = "SystemTabelaCbo_TipoDeDocumento"
                  Set rstComboDuplicatas = CreateObject("ADODB.RecordSet")
                  Set rstComboDuplicatas.ActiveConnection = CnnConexao
                  rstComboDuplicatas.Open SqlViewDuplicatas, , adOpenForwardOnly, adLockReadOnly
                  With rstComboDuplicatas
                       If .RecordCount > 0 Then .MoveFirst
                       comboDuplicataReceber.DataArray = .GetRows(.RecordCount)

                       If .RecordCount > 0 Then .MoveFirst
                       comboDuplicataServico.DataArray = .GetRows(.RecordCount)
                       .Close
                       Set rstComboDuplicatas = Nothing
                  End With

                  ' Modelo de NF
                  Dim rstModeloNF As New ADODB.Recordset
                  Dim SqlViewModeloNF As String

                  Let SqlViewModeloNF = "SPFaturamento_CboModeloNF"
                  Set rstModeloNF = CreateObject("ADODB.RecordSet")
                  Set rstModeloNF.ActiveConnection = CnnConexao
                  rstModeloNF.Open SqlViewModeloNF, , adOpenForwardOnly, adLockReadOnly
                  With rstModeloNF
                       If .RecordCount > 0 Then .MoveFirst
                       comboModeloNF.DataArray = .GetRows(.RecordCount)
                       .Close
                       Set rstModeloNF = Nothing
                  End With

        S_Message "Cria o cabecalho..."
                    With ListViewSerieNF
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Código", 1000, lvwColumnLeft
                           .ColumnHeaders.Add , , "Descrição", 2000, lvwColumnLeft
                           .ColumnHeaders.Add , , "Úl NF", 1000, lvwColumnRight
                           .ColumnHeaders.Add , , "Úl Impressão", 1000, lvwColumnRight
                     End With

        S_Message "Configuraçao local..."
                  Let lSave = False: S_Buttom "IO", lSave, Me
                  Let CountControl = 1
                  S_ShotCutKey IniToShowShortcutKeyboardKeys, rstSerieNF.AbsolutePosition, rstSerieNF.RecordCount, Me
                  Let pRecordCountActual = rstSerieNF.RecordCount
                  SListViewSerieNF

        S_Message "Posicionamento de registro..."
                  SPosicionamento

        S_EndOFMessage
        Exit Sub

GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
            Exit Sub

errGoForm_Load:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        ''on error Resume Next

        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)

        If IniRegisterRecordAny And lSave Then SToSave

        rstSerieNF.Close
        Set rstSerieNF = Nothing

        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewSerieNF_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewSerieNF, ColumnHeader.Index - 1
End Sub

Private Sub ListViewSerieNF_DblClick()
        SViewNFSerie
End Sub

Private Sub ListViewSerieNF_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewNFSerie
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyNew": SToNew
               Case "keySave": SToSave
               Case "keyExclude": SToExclude
               Case "keySearch": SToSearch
               Case "keyReport": SToReport
               Case "keyLast": SToLastRegister
               Case "keyNext": SToNextRegister
               Case "keyPrevious": SToPreviousRegister
               Case "keyFirst": SToFirstRegister
        End Select
End Sub

Private Sub TxtCodigo_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtCodigo_GotFocus()
        With txtCodigo
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtDescricao.SetFocus
        End If
End Sub

Private Sub txtCodigo_LostFocus()
        txtCodigo.BackColor = IniColorLostFocus
End Sub

Private Sub txtDataEmissao_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtDescricao_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtDescricao_GotFocus()
        With txtDescricao
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           comboDuplicataReceber.SetFocus
        End If
End Sub

Private Sub txtDescricao_LostFocus()
        txtDescricao.BackColor = IniColorLostFocus
End Sub

Private Sub txtUltimaNFGerada_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtUltimaNFGerada_GotFocus()
        With txtCodigo
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtUltimaNFImpressa_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub
