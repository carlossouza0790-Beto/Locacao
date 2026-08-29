VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FaturamentoFaturar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Faturamento por Medição"
   ClientHeight    =   8130
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   17340
   Icon            =   "Faturamento_Faturar.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   8130
   ScaleWidth      =   17340
   Begin VB.Frame FrameFaturar 
      Height          =   9375
      Left            =   120
      TabIndex        =   24
      Top             =   8010
      Visible         =   0   'False
      Width           =   17175
      Begin VB.TextBox txtObservacao 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   1020
         Left            =   6960
         MaxLength       =   255
         MultiLine       =   -1  'True
         TabIndex        =   39
         ToolTipText     =   "Observação da Fatura"
         Top             =   2640
         Width           =   9255
      End
      Begin VB.TextBox txtCondicoesPagamento 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   6960
         MaxLength       =   20
         TabIndex        =   26
         ToolTipText     =   "Condições de Pagamento"
         Top             =   720
         Width           =   3135
      End
      Begin VB.TextBox txtDescricaoFatura 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   1500
         Left            =   4800
         MultiLine       =   -1  'True
         TabIndex        =   25
         Tag             =   "C"
         Top             =   6960
         Width           =   8895
      End
      Begin SimpleCombo.Combo ComboSubGrupo 
         Height          =   315
         Left            =   6960
         TabIndex        =   27
         ToolTipText     =   "SubGrupo Financeiro"
         Top             =   1200
         Width           =   3255
         _ExtentX        =   5741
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
      Begin SimpleCombo.Combo ComboNaturezaOperacao 
         Height          =   315
         Left            =   6960
         TabIndex        =   28
         ToolTipText     =   "Transportadora"
         Top             =   2160
         Width           =   3255
         _ExtentX        =   5741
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
      Begin SimpleCombo.Combo ComboBanco 
         Height          =   315
         Left            =   6960
         TabIndex        =   29
         ToolTipText     =   "Inform o Banco para o Financeiro"
         Top             =   1680
         Width           =   3255
         _ExtentX        =   5741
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPagamento 
         Height          =   1575
         Left            =   6840
         TabIndex        =   30
         ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
         Top             =   3840
         Width           =   4860
         _ExtentX        =   8573
         _ExtentY        =   2778
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   12582912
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   3
         Left            =   9840
         TabIndex        =   31
         ToolTipText     =   "Não Gerar Fatura"
         Top             =   5520
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1720
         Caption         =   "Não Gerar Fatura"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Faturamento_Faturar.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   4
         Left            =   6960
         TabIndex        =   32
         ToolTipText     =   "Gerar Fatura"
         Top             =   5520
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1720
         Caption         =   "  Gerar Fatura"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Faturamento_Faturar.frx":0E98
         BackColor       =   14215660
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Observação Fatura:"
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
         Left            =   4800
         TabIndex        =   40
         Top             =   2640
         Width           =   1980
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Banco:"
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
         Index           =   8
         Left            =   6090
         TabIndex        =   38
         Top             =   1680
         Width           =   690
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Nat. Operação:"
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
         Left            =   5250
         TabIndex        =   37
         Top             =   2160
         Width           =   1530
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Sub-Grupo Financeiro:"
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
         Index           =   7
         Left            =   4560
         TabIndex        =   36
         Top             =   1200
         Width           =   2220
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Condições de Pagamento:"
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
         Index           =   16
         Left            =   4200
         TabIndex        =   35
         Top             =   720
         Width           =   2580
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "GERAR FATURA"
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
         Height          =   375
         Left            =   6600
         TabIndex        =   34
         Top             =   240
         Width           =   3975
      End
      Begin VB.Label labDescricaoFatura 
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição na Fatura"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   360
         Left            =   4800
         TabIndex        =   33
         Top             =   6600
         Width           =   6045
      End
   End
   Begin VB.Frame Frame1 
      Height          =   8055
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   17175
      Begin VB.TextBox txtTotalDesconto 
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
         ForeColor       =   &H00808080&
         Height          =   360
         Left            =   7875
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   41
         Text            =   "0,00"
         Top             =   7560
         Width           =   1575
      End
      Begin VB.TextBox txtTotalSeguro 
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
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   9720
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   23
         Text            =   "0,00"
         Top             =   7560
         Width           =   1575
      End
      Begin VB.TextBox txtTotalFrete 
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
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   11475
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   17
         Text            =   "0,00"
         Top             =   7560
         Width           =   1575
      End
      Begin VB.TextBox txtTotalFaturar 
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
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   13320
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   13
         Text            =   "0,00"
         Top             =   7560
         Width           =   1575
      End
      Begin VB.TextBox txtTotalOrcamento 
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
         ForeColor       =   &H00808080&
         Height          =   360
         Left            =   5715
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   2
         Text            =   "0,00"
         Top             =   7560
         Width           =   1935
      End
      Begin VB.CheckBox chkFormadeFaturar 
         Caption         =   "Calcular Valores por Medição"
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
         Height          =   435
         Left            =   10560
         TabIndex        =   1
         ToolTipText     =   "Faz a medição do periodo que ficou no cliente..."
         Top             =   960
         Width           =   3615
      End
      Begin SimpleCombo.Combo CboCliente 
         Height          =   315
         Left            =   120
         TabIndex        =   3
         ToolTipText     =   "Escolha o cliente que deseja faturar."
         Top             =   480
         Width           =   7455
         _ExtentX        =   13150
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
      Begin rdActiveDate.ActiveDate ActiveDateInicial 
         Height          =   315
         Left            =   9240
         TabIndex        =   4
         Top             =   480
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
      Begin rdActiveDate.ActiveDate ActiveDateFinal 
         Height          =   315
         Left            =   10560
         TabIndex        =   5
         Top             =   480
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   1
         Left            =   15120
         TabIndex        =   10
         ToolTipText     =   "Faturar Pedidos Selecionados"
         Top             =   2760
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
         Caption         =   " Faturar        "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Faturamento_Faturar.frx":1098
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   0
         Left            =   15120
         TabIndex        =   11
         ToolTipText     =   "Sair da Emissão de Fatura"
         Top             =   4440
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
         Caption         =   "Sair              "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Faturamento_Faturar.frx":1298
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   2
         Left            =   15120
         TabIndex        =   12
         ToolTipText     =   "Carregar Pedidos"
         Top             =   1920
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
         Caption         =   "Carregar     "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Faturamento_Faturar.frx":148C
         BackColor       =   14215660
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid 
         Height          =   5295
         Left            =   120
         TabIndex        =   14
         Top             =   1920
         Width           =   14895
         _ExtentX        =   26273
         _ExtentY        =   9340
         _Version        =   393216
         BackColorFixed  =   16711680
         ForeColorFixed  =   4210752
         BackColorSel    =   8388608
         ForeColorSel    =   255
         GridColorFixed  =   255
         AllowUserResizing=   1
         Appearance      =   0
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin SimpleCombo.Combo CboObra 
         Height          =   315
         Left            =   120
         TabIndex        =   15
         ToolTipText     =   "Se deseja faturar todas as obras, deixe o campo em branco."
         Top             =   1080
         Width           =   7455
         _ExtentX        =   13150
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   5
         Left            =   15120
         TabIndex        =   20
         ToolTipText     =   "Visualizar a Fatura antes de concluir."
         Top             =   3600
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
         Caption         =   "Visualizar    "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Faturamento_Faturar.frx":1675
         BackColor       =   14215660
      End
      Begin VB.CheckBox ChkMarcarTodos 
         Caption         =   "Marcar Todos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   10560
         TabIndex        =   21
         Top             =   1440
         Width           =   1695
      End
      Begin VB.Label LabelFaturar 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Descontos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   2
         Left            =   7920
         TabIndex        =   42
         Top             =   7320
         Width           =   1515
      End
      Begin VB.Label LblFormaFaturar 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Faturar Contratos Cheios"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   270
         Left            =   5040
         TabIndex        =   22
         Top             =   1560
         Width           =   3675
      End
      Begin VB.Label LabelFaturar 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total de Seguros"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   3
         Left            =   9720
         TabIndex        =   19
         Top             =   7320
         Width           =   1605
      End
      Begin VB.Label LabelFaturar 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total de Fretes"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   0
         Left            =   11400
         TabIndex        =   18
         Top             =   7320
         Width           =   1425
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Obra:"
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
         Left            =   120
         TabIndex        =   16
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   840
         Width           =   555
      End
      Begin VB.Label LabelFaturar 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total a Faturar:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   5
         Left            =   13275
         TabIndex        =   9
         Top             =   7320
         Width           =   1470
      End
      Begin VB.Label LabelFaturar 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total de Orçamentos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   210
         Index           =   1
         Left            =   5640
         TabIndex        =   8
         Top             =   7320
         Width           =   1965
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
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
         Left            =   120
         TabIndex        =   7
         ToolTipText     =   "Descrição por extenso da CFOP..."
         Top             =   240
         Width           =   765
      End
      Begin VB.Label labContasPagar 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Período de:"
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
         Left            =   9960
         TabIndex        =   6
         Top             =   240
         Width           =   1125
      End
   End
   Begin MSComctlLib.ImageList ImageListClientes 
      Left            =   11520
      Top             =   7080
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
            Picture         =   "Faturamento_Faturar.frx":187B
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_Faturar.frx":1CCF
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_Faturar.frx":1FEB
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_Faturar.frx":2307
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_Faturar.frx":275B
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_Faturar.frx":28B5
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_Faturar.frx":2A0F
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_Faturar.frx":8CB5
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_Faturar.frx":8FCF
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_Faturar.frx":9421
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Line Line3 
      X1              =   2520
      X2              =   2520
      Y1              =   -1080
      Y2              =   -1200
   End
End
Attribute VB_Name = "FaturamentoFaturar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstFaturasUnificadas As New ADODB.Recordset
Dim rstFaturasUnificadasVisualizacao As New ADODB.Recordset
Dim rstFaturasUnificadasContratosVisualizacao As New ADODB.Recordset
Dim rstTempEquipamentos As New ADODB.Recordset
Dim cmdTempEquipamentos As New ADODB.Command
Dim IDFatura As Long
Dim aDiaFatura() As Integer
Dim axUltimaFatura As Long
Dim Celula As String
Dim Forloop As Integer
Dim TotalSelecionado As Double
Dim TotalFrete As Double
Dim TotalSeguro As Double
Dim TotalMedicao As Double
Dim TotalCalculado As Double
Dim Unitario As Double
Dim CountGrid As Integer
Dim TipoFinanceiro As String
Dim FlagDescricaoUnica As Boolean
Dim Contratos As String

Private Sub SFaturaDescricaoUnica()
         Dim rstFaturaDescricaoUnica As New ADODB.Recordset
         Dim cmdFaturaDescricaoUnica As New ADODB.Command
             
         Let SqlView = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
          
          Set rstFaturaDescricaoUnica = CreateObject("ADODB.RecordSet")
          Set rstFaturaDescricaoUnica.ActiveConnection = CnnConexao
              rstFaturaDescricaoUnica.Open SqlView, , adOpenKeyset, adCmdTable
          With rstFaturaDescricaoUnica
                   If .RecordCount > 0 Then
                      .MoveLast: .MoveFirst
                      If !FlagDescricaoUnicaFatura Then
                          labDescricaoFatura.Visible = True
                          txtDescricaoFatura.Visible = True
                          FlagDescricaoUnica = True
                      Else
                          labDescricaoFatura.Visible = False
                          txtDescricaoFatura.Visible = False
                          FlagDescricaoUnica = False
                      End If
                   End If
          End With
End Sub
Private Sub SCboObra()
                  
                  Dim rstObra As New ADODB.Recordset
                  Dim cmdObra As New ADODB.Command
                  CboObra.Clear
                  
                  Set cmdObra.ActiveConnection = CnnConexao
                      cmdObra.CommandText = "SP_ReturnObrasCliente"
                  Set rstObra = cmdObra.Execute(, CboCliente.id, adCmdStoredProc)
                  With rstObra
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          CboObra.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstObra = Nothing
                       Set cmdObra = Nothing
                  End With
End Sub

Private Sub SCombos()
        S_Message "Carregando clientes"
                  Dim rstCombos As New ADODB.Recordset
                  Dim cmdCombos As New ADODB.Command
                  
                  Set cmdCombos.ActiveConnection = CnnConexao
                      cmdCombos.CommandText = "SPVendas_ReturnCadastroCliente"
                  Set rstCombos = cmdCombos.Execute(, EmpresaID, adCmdStoredProc)
                  With rstCombos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          CboCliente.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombos = Nothing
                       Set cmdCombos = Nothing
                  End With
                  
       S_Message "Carregando Natureza de Operação"
                  Set cmdCombos.ActiveConnection = CnnConexao
                      cmdCombos.CommandText = "SPReturn_TabelaNaturezaOperacao"
                  Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
                  With rstCombos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboNaturezaOperacao.DataArray = .GetRows(.RecordCount)
                          
                       End If
                       .Close
                       Set rstCombos = Nothing
                       Set cmdCombos = Nothing
                  End With
                  
      S_Message "Carregando SubGrupo"
                  Set cmdCombos.ActiveConnection = CnnConexao
                      cmdCombos.CommandText = "SPReturn_TabelaSubGrupo"
                  Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
                  With rstCombos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboSubGrupo.DataArray = .GetRows(.RecordCount)
                          
                       End If
                       .Close
                       Set rstCombos = Nothing
                       Set cmdCombos = Nothing
                  End With
      S_Message "Carregando Bancos..."
               Set cmdCombos.ActiveConnection = CnnConexao
                   cmdCombos.CommandText = "Pesquisa_Bancos"
               Set rstCombos = cmdCombos.Execute(, EmpresaID, adCmdStoredProc)
               With rstCombos
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComboBanco.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                     Set rstCombos = Nothing
                     Set cmdCombos = Nothing
                 End With
        S_EndOFMessage

End Sub


Private Sub SCondicaoDePagamento()
          Dim NovoValor As Currency
          Dim CountVezes As Integer
          Dim ADataE As Date
          
          If Len(Trim(txtCondicoesPagamento.Text)) = 0 Then txtCondicoesPagamento.Text = 0
          
          
          SGradeCondicoesPagamento
          With MSHFlexGridPagamento
               .Row = 1
               If InStr(1, UCase(txtCondicoesPagamento.Text), "VISTA") > 0 Then
                  .TextMatrix(.Row, 0) = Format(txtTotalFaturar.Text, cMaskCurrency)
                  .TextMatrix(.Row, 1) = Format(Date, cMaskDateFour)
                  .TextMatrix(.Row, 2) = F_Week(Format(Date, cMaskDateFour), IniToShowExtenseDate)
               Else
                  'Trazer os dias e quantidade
                  SDiasParaFaturar txtCondicoesPagamento.Text & "/"
                  Let NovoValor = Round(CDbl(txtTotalFaturar.Text) / UBound(aDiaFatura), 2)
                  For CountVezes = 1 To UBound(aDiaFatura)
                      If CountVezes = 1 Then
                         If (NovoValor * UBound(aDiaFatura)) <> CDbl(txtTotalFaturar.Text) Then
                            .TextMatrix(CountVezes, 0) = Format(NovoValor + CDbl(txtTotalFaturar.Text) - (NovoValor * UBound(aDiaFatura)), cMaskCurrency)
                         Else
                            .TextMatrix(CountVezes, 0) = Format(NovoValor, cMaskCurrency)
                         End If
                      Else
                         .TextMatrix(CountVezes, 0) = Format(NovoValor, cMaskCurrency)
                      End If
                              
                      ' Validar a data pelo Fim de Semana
                      ADataE = (CDate(Date) + (aDiaFatura(CountVezes) - 1))
                      Do While True
                               If Is_EndOFWeek(ADataE) Then
                                      If IniHolidayToAccept Then Exit Do
                                      If IniHolidayAfter Then
                                         ADataE = F_NewDate(ADataE, "+")
                                      ElseIf IniHolidayBefore Then
                                             ADataE = F_NewDate(ADataE, "-")
                                      End If
                               Else
                                      Exit Do
                               End If
                      Loop
                      .TextMatrix(CountVezes, 1) = Format(ADataE, cMaskDateFour)
                      .TextMatrix(CountVezes, 2) = F_Week(ADataE, IniToShowExtenseDate)
                      .AddItem vbNullString
                  Next
                  S_FlexColor &HE0E0E0, &H80000005, MSHFlexGridPagamento
                         
                  .Row = 1: .Col = 1
                  .SetFocus
               End If
          End With
          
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
Private Sub SGradeCondicoesPagamento()
        With MSHFlexGridPagamento
             .Clear: .Rows = 2: .Cols = 3: .Row = 0
             .Col = 0: .ColWidth(0) = 1500: .Text = "Valor": .ColAlignment(0) = flexAlignRightCenter
             .Col = 1: .ColWidth(1) = 1500: .Text = "Data": .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .ColWidth(2) = 1500: .Text = "Semana.": .ColAlignment(2) = flexAlignLeftCenter
             .Row = 1: .Col = 0
        End With
End Sub

Private Sub SIntegrandoAoFinanceiro()
            On Error GoTo ErrIntegrandoAoFinanceiro

            Rem *** INCLUIDO OS ITENS DO ORCAMENTO **************************
            S_Message "Gravando os detalhes da Requisicao"
                      Dim cmdInsetFinanceiro As New ADODB.Command
                      Dim parInsetFinanceiro As New ADODB.Parameter
                      Dim CountDetalhes As Integer
                      If MSHFlexGridPagamento.Rows = 1 Then
                          S_ErroBox "Não foi informado nenhum valor para ser carregado no financeiro", _
                                    "Informe uma Condição de Pagamento cadastrada", _
                                    "Consistência de Dados"
                          Exit Sub
                      End If
                      For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
                           With cmdInsetFinanceiro
                           Set .ActiveConnection = CnnConexao
                           .CommandText = "SPInsert_IntegracaoComFinanceiro"
                           .CommandType = adCmdStoredProc
                           If Trim(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
                              Set parInsetFinanceiro = .CreateParameter("parDataCadastro", adDate, , , Date): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDEstabelecimento", adInteger, , , CboCliente.id): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDEmpresa", adInteger, , , EmpresaID): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDDocumento", adInteger, , , 9): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDocumento", adChar, , 50, axUltimaFatura): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parNotaFiscal", adChar, , 10, axUltimaFatura): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parTipo", adChar, , 5, TipoFinanceiro): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDSubGrupo", adInteger, , , ComboSubGrupo.id): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parValor", adCurrency, , 12, CDbl(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0))): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDataPrevisao", adDate, , 10, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1)): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDataVencimento", adDate, , 10, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1)): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDataPagamento", adDate, , 10, Null): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDBanco", adInteger, , 12, ComboBanco.id): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parValorPago", adCurrency, , 12, 0): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parObjeto", adChar, , 50, ActiveDateInicial.Text & " A " & ActiveDateFinal.Text): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDPedido", adInteger, , 10, 0): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parFlagOperacao", adBoolean, , 12, True): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parFlagStatus", adBoolean, , 12, False): .Parameters.Append parInsetFinanceiro
                              .Execute
                          End If
                          Set cmdInsetFinanceiro = Nothing
                          Set parInsetFinanceiro = Nothing
                          End With
                      Next
                      
ErrIntegrandoAoFinanceiro:
        S_EndOFMessage
End Sub

Private Sub SToCancel()

End Sub

Private Sub SToNew()
        Dim Controles As Control
        
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.id = 0
        Next
        FrameFaturar.Visible = False
        CboCliente.id = 0
        CboObra.id = 0
        ActiveDateInicial.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
        ActiveDateFinal.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
        txtTotalOrcamento = "0,00"
        txtTotalFrete.Text = "0,00"
        txtTotalSeguro.Text = "0,00"
        txtTotalFaturar.Text = "0,00"
        STituloGrade
End Sub

Private Sub SCarregarDados()
        Dim CountForBar As Integer
        Dim Fatura As String
        Dim rstCarregarDados As New ADODB.Recordset
        Dim cmdCarregarDados As New ADODB.Command
         
        If CboObra.id = 0 Then
                Set cmdCarregarDados.ActiveConnection = CnnConexao
                    cmdCarregarDados.CommandText = "SPVendas_ReturnGerarFaturaTodasObras"
                Set rstCarregarDados = cmdCarregarDados.Execute(, Array(EmpresaID, CboCliente.id, ActiveDateInicial.Text, ActiveDateFinal.Text), adCmdStoredProc)
        Else
                Set cmdCarregarDados.ActiveConnection = CnnConexao
                    cmdCarregarDados.CommandText = "SPVendas_ReturnGerarFatura"
                Set rstCarregarDados = cmdCarregarDados.Execute(, Array(EmpresaID, CboCliente.id, CboObra.id, ActiveDateInicial.Text, ActiveDateFinal.Text), adCmdStoredProc)
        End If
        With rstCarregarDados
            S_Message "Carga de registro..."
                    STituloGrade
                    
                    If .RecordCount = 0 Then
                            S_ErroBox "Não há dados nos parametros escolhidos.", _
                                      "Informe os parametros novamente e clique em Carregar.", _
                                      "Validação de Faturamento"
                              Exit Sub
                    
                    Else
                            .MoveLast: .MoveFirst
                            txtTotalOrcamento.Text = 0
                            
                            Do While Not .EOF
                                    If Not IsNull(!NumeroFatura) Then
                                       Fatura = !NumeroFatura
                                    Else
                                       Fatura = vbNullString
                                    End If
                                    If Fatura = vbNullString Then

                                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Orcamento
                                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!ID_Orcamento), vbNullString, F_Zero(CStr(!ID_Orcamento), 5))
                                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!DataInicioContrato), vbNullString, !DataInicioContrato)
                                            If !Situacao = "ENCERRADO" And EmpresaCNPJ <> "21.182.022/0001-90" Then
                                                MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!DataEncerramento), vbNullString, !DataEncerramento)
                                            Else
                                                MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
                                            End If
                                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = Format(IIf(IsNull(!ValorFrete), 0, !ValorFrete), cMaskCurrency)
                                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 7) = Format(IIf(IsNull(!ValorSeguro), 0, !ValorSeguro), cMaskCurrency)
                                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 8) = Format(IIf(IsNull(!TotalOrcamento), 0, !TotalOrcamento), cMaskCurrency)
                                            If chkFormadeFaturar.Value Then
                                                If Month(!DataInicioContrato) <> Month(ActiveDateInicial.Text) Then
                                                        If !Situacao = "ENCERRADO" Then
                                                                MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 9) = DateDiff("d", CDate(!DataInicioContrato), CDate(!DataEncerramento)) + 1 & " Dias"
                                                        Else
                                                                MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 9) = DateDiff("d", CDate(!DataInicioContrato), F_LastDateOfMonth(ActiveDateFinal.Text)) + 1 & " Dias"
                                                        End If
                                                
                                                Else
                                            
                                                        If Month(!DataInicioContrato) = Month(ActiveDateInicial.Text) Then
                                                            'If DateDiff("d", !DataInicioContrato, F_LastDateOfMonth(Date)) > 30 Then
                                                             If !Situacao = "ENCERRADO" Then
                                                                   MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 9) = DateDiff("d", CDate(!DataInicioContrato), CDate(!DataEncerramento)) + 1 & " Dias"
                                                                   
                                                             Else
                                                                   MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 9) = DateDiff("d", CDate(!DataInicioContrato), F_LastDateOfMonth(ActiveDateFinal.Text)) + 1 & " Dias"
                                                             End If
                                                        
                                                        Else
                                                            If Month(!DataVencimentoLocacao) = Month(ActiveDateInicial.Text) Then
                                                                     MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 9) = DateDiff("d", CDate("01/" & Right(ActiveDateInicial.Text, 7)), CDate(!DataVencimentoLocacao)) + 1 & " Dias"
                                                            End If
                                                        End If
                                                End If
                                            Else
                                                If !Situacao = "ENCERRADO" Then
                                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 9) = !DataInicioContrato & " a " & !DataEncerramento '"Periodo Total"
                                                Else
                                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 9) = !DataInicioContrato & " a " & !DataVencimentoLocacao
                                                End If
                                            End If
                                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 10) = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 11) = IIf(IsNull(!Periodo), vbNullString, Left(!Periodo, 23))
                                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 12) = Format(IIf(IsNull(!TotalOrcamento), 0, !TotalOrcamento), cMaskCurrency)
                                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 13) = IIf(IsNull(!CEI), vbNullString, !CEI)
                                            MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 14) = Format(IIf(IsNull(!ValorDesconto), 0, !ValorDesconto), cMaskCurrency)
                                            
                                            MSHFlexGrid.AddItem vbNullString
                                            txtTotalOrcamento.Text = txtTotalOrcamento.Text + !TotalOrcamento
                                    End If
                                    .MoveNext
                            Loop
                    End If
        End With
        txtTotalOrcamento.Text = Format(txtTotalOrcamento.Text, cMaskCurrency)
        StoRecalculaValores
        S_EndOFMessage
End Sub
Private Sub SSomaPedidosSelecionados()
        On Error Resume Next
        txtTotalFrete.Text = 0
        txtTotalSeguro.Text = 0
        txtTotalDesconto.Text = 0
        txtTotalFaturar.Text = 0
        TotalSelecionado = 0
        TotalFrete = 0
        With MSHFlexGrid
             For CountGrid = 1 To .Rows - 1
                  .Col = 1
                  Celula = .TextMatrix(CountGrid, 1)
                  .Row = CountGrid
                  If .CellBackColor = vbGreen And .TextMatrix(CountGrid, 8) <> vbNullString Then
                         TotalFrete = TotalFrete + .TextMatrix(CountGrid, 6)
                         TotalSeguro = TotalSeguro + .TextMatrix(CountGrid, 7)
                         txtTotalDesconto.Text = txtTotalDesconto.Text + CDbl(.TextMatrix(CountGrid, 14))
                         TotalSelecionado = TotalSelecionado + .TextMatrix(CountGrid, 8)
                  End If
                  txtTotalFaturar.Text = txtTotalFaturar.Text + .TextMatrix(CountGrid, 8)
             Next
        End With
        txtTotalFrete.Text = Format(CDbl(TotalFrete), cMaskCurrency)
        txtTotalSeguro.Text = Format(CDbl(TotalSeguro), cMaskCurrency)
        txtTotalDesconto.Text = Format(txtTotalDesconto.Text, cMaskCurrency)
        'txtTotalFaturar.Text = TotalSelecionado + TotalFrete + TotalSeguro - txtTotalDesconto.Text
        txtTotalFaturar.Text = Format(TotalSelecionado, cMaskCurrency)
End Sub

Private Sub StoRecalculaValores()
        On Error Resume Next
        txtTotalFrete.Text = 0
        txtTotalSeguro.Text = 0
        txtTotalFaturar.Text = 0
        txtTotalDesconto.Text = 0
        TotalSelecionado = 0
        txtTotalOrcamento.Text = 0
        Dim TotalCalculadoMedicao As Double
        Dim rstCarregarDados As New ADODB.Recordset
        Dim cmdCarregarDados As New ADODB.Command
        TotalCalculadoMedicao = 0

       'MEDICAO
       If chkFormadeFaturar.Value Then
              With MSHFlexGrid
                    For CountGrid = 1 To .Rows - 1
                         .Col = 1
                         Celula = .TextMatrix(CountGrid, 1)
                         .Row = CountGrid
                         If .TextMatrix(CountGrid, 1) <> vbNullString And .TextMatrix(CountGrid, 12) <> vbNullString Then
                                TotalCalculadoMedicao = 0
                                Set cmdCarregarDados.ActiveConnection = CnnConexao
                                    cmdCarregarDados.CommandText = "SPVendas_ReturnCalcularTotalFaturaMedicao"
                                Set rstCarregarDados = cmdCarregarDados.Execute(, .TextMatrix(CountGrid, 1), adCmdStoredProc)
                                Do While Not rstCarregarDados.EOF
                                    If Not IsNull(rstCarregarDados!DataDevolucao) Then
                                       TotalCalculadoMedicao = TotalCalculadoMedicao + Round((rstCarregarDados!Total / 30) * (DateDiff("d", CDate(rstCarregarDados!DataInicioContrato), CDate(rstCarregarDados!DataDevolucao)) + 1), 2)
                                    Else
                                        If Not IsNull(rstCarregarDados!DataEncerramento) Then
                                           TotalCalculadoMedicao = TotalCalculadoMedicao + Round((rstCarregarDados!Total / 30) * (DateDiff("d", CDate(rstCarregarDados!DataInicioContrato), CDate(rstCarregarDados!DataEncerramento)) + 1), 2)
                                        Else
                                           TotalCalculadoMedicao = TotalCalculadoMedicao + Round((rstCarregarDados!Total / 30) * (DateDiff("d", CDate(rstCarregarDados!DataInicioContrato), F_LastDateOfMonth(ActiveDateFinal.Text)) + 1), 2)
                                        End If
                                                                       
                                    End If
                                   rstCarregarDados.MoveNext
                                Loop
                                .TextMatrix(CountGrid, 8) = Format(TotalCalculadoMedicao, cMaskCurrency)
                         End If
                           
                    Next
                    
               End With

        Else
                  With MSHFlexGrid
                    For CountGrid = 1 To .Rows - 1
                         .Col = 1
                         Celula = .TextMatrix(CountGrid, 1)
                         .Row = CountGrid
                         If .TextMatrix(CountGrid, 8) <> vbNullString And .TextMatrix(CountGrid, 12) <> vbNullString Then
                             If chkFormadeFaturar.Value Then
                                 If .TextMatrix(CountGrid, 9) = "Periodo Total" Then
                                     .TextMatrix(CountGrid, 8) = Format(.TextMatrix(CountGrid, 12), cMaskCurrency)
                                 Else
                                    .TextMatrix(CountGrid, 8) = Format((CDbl(.TextMatrix(CountGrid, 12)) / 30) * Val(F_OnlyNumbers(.TextMatrix(CountGrid, 9))), cMaskCurrency)
                                 End If
                             Else
                                .TextMatrix(CountGrid, 8) = Format(.TextMatrix(CountGrid, 12), cMaskCurrency)
                             End If
                        End If
                        If .CellBackColor = vbGreen And .TextMatrix(CountGrid, 8) <> vbNullString Then
                             TotalFrete = TotalFrete + .TextMatrix(CountGrid, 6)
                             TotalSeguro = TotalSeguro + .TextMatrix(CountGrid, 7)
                             txtTotalDesconto.Text = txtTotalDesconto.Text + CDbl(.TextMatrix(CountGrid, 14))
                             TotalSelecionado = TotalSelecionado + .TextMatrix(CountGrid, 8)
                        End If
                         If .TextMatrix(CountGrid, 8) <> vbNullString Then txtTotalOrcamento.Text = Format(txtTotalOrcamento.Text + CDbl(.TextMatrix(CountGrid, 8)), cMaskCurrency)
                    Next
                
                 End With
        End If
        txtTotalFrete.Text = Format(CDbl(TotalFrete), cMaskCurrency)
        txtTotalSeguro.Text = Format(CDbl(TotalSeguro), cMaskCurrency)
        txtTotalDesconto.Text = Format(txtTotalDesconto.Text, cMaskCurrency)
        txtTotalFaturar.Text = Format(CDbl(TotalSelecionado), cMaskCurrency)
End Sub
Private Sub SToExit()
        Unload Me
End Sub

Private Sub ActiveDateFinal_GotFocus()
        With ActiveDateInicial
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActiveDateFinal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SCarregarDados
End Sub

Private Sub ActiveDateFinal_LostFocus()
        ActiveDateFinal.BackColor = IniColorLostFocus
End Sub

Private Sub ActiveDateInicial_GotFocus()
        With ActiveDateInicial
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActiveDateInicial_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ActiveDateFinal.SetFocus
End Sub

Private Sub ActiveDateInicial_LostFocus()
        ActiveDateInicial.BackColor = IniColorLostFocus
End Sub

Private Sub CboObra_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then ActiveDateInicial.SetFocus
End Sub

Private Sub chkFormadeFaturar_Click()
        chkFormadeFaturar.FontBold = IIf(chkFormadeFaturar.Value = 1, True, False)
        If chkFormadeFaturar.Value Then
             LblFormaFaturar.Caption = "Faturar Contratos por Medição"
        Else
             LblFormaFaturar.Caption = "Faturar Contratos Sem Medição"
        End If
        StoRecalculaValores
        
End Sub

Private Sub ChkMarcarTodos_Click()
        Dim CountDetalhes As Integer
        If ChkMarcarTodos.Value Then
                  With MSHFlexGrid
                          For CountDetalhes = 1 To .Rows - 1
                                  .Row = CountDetalhes
                                  For Forloop = 0 To .Cols - 1
                                       .Col = Forloop
                                       .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                                       .CellForeColor = vbBlack 'Muda a Cor da Letra
                                  Next
                          Next
                 End With
                 StoRecalculaValores
        Else
                  With MSHFlexGrid
                          For CountDetalhes = 1 To .Rows - 1
                                  .Row = CountDetalhes
                                  For Forloop = 0 To .Cols - 1
                                       .Col = Forloop
                                       .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                                       .CellForeColor = vbBlack 'Muda a Cor da Letra
                                  Next
                          Next
                 End With
                 
        End If
        SSomaPedidosSelecionados
        
End Sub

Private Sub ComboBanco_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboNaturezaOperacao.SetFocus
End Sub

Private Sub cboCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
            SCboObra
            CboObra.SetFocus
         End If
End Sub


Private Sub ComboNaturezaOperacao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtObservacao.SetFocus
End Sub

Private Sub ComboSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboBanco.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_Message "Janela da Tabela de Faturamento..."
                  Let VersaoWin = "V1.0.0.1 - Faturamento"
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  Show
                  Me.Top = 60
                  S_BackColor Me
        
        S_Message "Títulos da grade..."
                STituloGrade
                SCombos
                                
        S_Message "Verificando se existe arquivo..."
                  ActiveDateInicial.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
                  ActiveDateFinal.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
                  CboCliente.SetFocus
                  
        S_EndOFMessage
        Exit Sub
        
errGoForm_Load:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            SToExit
            Exit Sub
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstFaturasUnificadas.Close
        rstFaturasUnificadasContratosVisualizacao.Close
End Sub

Private Sub SGerarFatura()
         On Error GoTo errorGerarFatura
        
         S_Message "Ativando Impressão de Fatura..."
        
         Dim rstUltimaFatura As New ADODB.Recordset
         Dim cmdUltimaFatura As New ADODB.Command
        
         Dim IDFatura As Long
             
         Let SqlView = "Select * From Vendas_ConfiguracaoFaturamento " & _
                               "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
          
          Set rstUltimaFatura = CreateObject("ADODB.RecordSet")
          Set rstUltimaFatura.ActiveConnection = CnnConexao
          rstUltimaFatura.Open SqlView, , adOpenKeyset, adCmdTable
             
          CnnConexao.BeginTrans
          
          MSGAlerta.titulo = "Gerar Fatura"
          MSGAlerta.Mensagem = "Preparando Dados para Impressão. Aguarde!"
          MSGAlerta.Show
          DoEvents
          TipoFinanceiro = "1"
          With rstUltimaFatura
                   If .RecordCount > 0 Then
                      .MoveLast: .MoveFirst
                     'S_RegistraLogErros 0, !UltimaFatura, "UltimaFatura Campo"
                     'axUltimaFatura = Val(!UltimaFatura) + 1
                     'S_RegistraLogErros 0, axUltimaFatura, "UltimaFatura - Variavel"
                     'axUltimaFatura = F_Zero(Str(axUltimaFatura), 6)
                    ' !UltimaFatura = axUltimaFatura
                     If Left(EmpresaNome, 2) <> "WG" Then
                            axUltimaFatura = Val(!UltimaFatura) + 1
                            axUltimaFatura = F_Zero(Str(axUltimaFatura), 6)
                            !UltimaFatura = axUltimaFatura
                            TipoFinanceiro = "1"
                      Else
                            axUltimaFatura = Val(!UltimaFaturaSemRecolhimento) + 1
                            axUltimaFatura = F_Zero(Str(axUltimaFatura), 6)
                            !UltimaFaturaSemRecolhimento = axUltimaFatura
                            TipoFinanceiro = "2"
                      End If
                     .Update
                     .Requery
                   Else
                        S_ErroBox "Problemas ao gerar o numero da Fatura. ", _
                                  "Verificar em Configuração de Faturamento, o Valor da Ultima Fatura Gerada", _
                                  "Validação de Campo..."
                        Exit Sub
                   End If
           End With
           Dim CountFor As Integer
           Dim sqlFaturasUnificadas As String
           Dim axPedidos As String
           Dim axContratos As String
           Dim axValor1 As Double
           Dim axVencimento1 As String
           Dim axValor2 As Double
           Dim axVencimento2 As String
           Dim axValor3 As Double
           Dim axVencimento3 As String
           Dim Obra As String * 50
           
           axVencimento1 = vbNullString
           axVencimento2 = vbNullString
           axVencimento3 = vbNullString
           
           'Pega os Vencimentos
           With MSHFlexGridPagamento
               For CountFor = 1 To .Rows - 1
                   If Trim(.TextMatrix(CountFor, 1)) <> vbNullString Then
                         If CountFor = 1 Then
                             axValor1 = CDbl(.TextMatrix(CountFor, 0))
                             axVencimento1 = .TextMatrix(CountFor, 1)
                         End If
                         If CountFor = 2 Then
                             axValor2 = Format(.TextMatrix(CountFor, 1), cMaskCurrency)
                             axVencimento2 = .TextMatrix(CountFor, 1)
                         End If
                         If CountFor = 3 Then
                             axValor3 = Format(.TextMatrix(CountFor, 1), cMaskCurrency)
                             axVencimento3 = .TextMatrix(CountFor, 1)
                         End If
                   End If
                Next
           End With
           
           Let sqlFaturasUnificadas = "Select * From Vendas_OrcamentosFaturasUnificadas " & _
                                      "Where (((Vendas_OrcamentosFaturasUnificadas.FlagExclusao)=False) and ((Vendas_OrcamentosFaturasUnificadas.ID_Empresa)=" & EmpresaID & ")) " & _
                                      "order by ID_OrcamentoFaturaUnificada"


           Set rstFaturasUnificadas = CreateObject("ADODB.RecordSet")
           Set rstFaturasUnificadas.ActiveConnection = CnnConexao
               rstFaturasUnificadas.Open sqlFaturasUnificadas, , adOpenKeyset, adCmdTable
           With rstFaturasUnificadas
                     Rem *** GRAVANDO CABEÇA DO FATURA UNIFICADA ***
                    .AddNew
                    !ID_Empresa = EmpresaID
                    !NumeroFatura = axUltimaFatura
                    !DataFatura = Date
                    !ID_Cliente = CboCliente.id
                    !ID_Obra = CboObra.id
                    !ID_NaturezaOperação = ComboNaturezaOperacao.id
                    !CondicoesPagamento = IIf(Trim(txtCondicoesPagamento.Text) = vbNullString, Null, txtCondicoesPagamento.Text)
                    !Periodo = ActiveDateInicial.Text & " a " & ActiveDateFinal.Text
                    !TotalFrete = IIf(Trim(txtTotalFrete.Text) = vbNullString, "0", Replace(Replace(txtTotalFrete.Text, ".", ""), ",", "."))
                    !TotalSeguro = IIf(Trim(txtTotalSeguro.Text) = vbNullString, "0", Replace(Replace(txtTotalSeguro.Text, ".", ""), ",", "."))
                    !TotalDesconto = IIf(Trim(txtTotalDesconto.Text) = vbNullString, "0", Replace(Replace(txtTotalDesconto.Text, ".", ""), ",", "."))
                    !TotalFatura = IIf(Trim(txtTotalFaturar.Text) = vbNullString, "0", Replace(Replace(txtTotalFaturar.Text, ".", ""), ",", "."))
                    !Pedidos = IIf(Trim(axPedidos) = vbNullString, Null, axPedidos)
                    !Parcela1 = IIf(Trim(axValor1) = vbNullString, 0, Replace(Replace(axValor1, ".", ""), ",", "."))
                    !Vencimento1 = IIf(Trim(axVencimento1) = vbNullString, Null, axVencimento1)
                    !Parcela2 = IIf(Trim(axValor2) = vbNullString, 0, Replace(Replace(axValor2, ".", ""), ",", "."))
                    !Vencimento2 = IIf(Trim(axVencimento2) = vbNullString, Null, axVencimento2)
                    !Parcela3 = IIf(Trim(axValor3) = vbNullString, 0, Replace(Replace(axValor3, ".", ""), ",", "."))
                    !Vencimento3 = IIf(Trim(axVencimento3) = vbNullString, Null, axVencimento3)
                    !Contratos = IIf(Trim(Contratos) = vbNullString, Null, Contratos)
                    !DescricaoFatura = IIf(Trim(txtDescricaoFatura.Text) = vbNullString, Null, txtDescricaoFatura.Text)
                    !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                    !Elaborado = pUsuarioLogado
                    !DataCadastro = Date
                    .Update
                    .Requery
                    Let IDFatura = CnnConexao.Execute("Select max(ID_OrcamentoFaturaUnificada) From Vendas_OrcamentosFaturasUnificadas")(0).Value
           End With
           
           Dim Cmd As New ADODB.Command
           Dim IDOrcamento As Long
           Dim PeriodoLocacao As String
           Dim SituacaoLocacao As String
           
           With MSHFlexGrid
               For CountFor = 1 To .Rows - 1
                  
                   If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                          .Col = 1
                           Celula = .TextMatrix(CountFor, 1)
                          .Row = CountFor
                          If .CellBackColor = vbGreen Then
                                 Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
                                 IDOrcamento = .TextMatrix(CountFor, 0)
                                 Set cmdTempEquipamentos.ActiveConnection = CnnConexao
                                     cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
                                 Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(.TextMatrix(CountFor, 0), EmpresaID), adCmdStoredProc)
                                 With rstTempEquipamentos
                                           If .RecordCount > 0 Then
                                              .MoveLast: .MoveFirst
                                              TotalMedicao = 0
                                              Do While Not .EOF
                                                   If chkFormadeFaturar.Value = 1 Then
                                                   TotalMedicao = 0
                                                          ' If MSHFlexGrid.TextMatrix(CountFor, 9) = "Periodo Total" Then
                                                          '     Unitario = !Valor
                                                          '     TotalMedicao = !Total
                                                          '     TotalCalculado = TotalCalculado + TotalMedicao
                                                          ' Else
                                                            If Not IsNull(!DataDevolucao) Then
                                                               Unitario = Round((!Valor / 30) * (DateDiff("d", CDate(!DataInicioContrato), CDate(!DataDevolucao)) + 1), 2)
                                                               TotalMedicao = Round((!Total / 30) * (DateDiff("d", CDate(!DataInicioContrato), CDate(!DataDevolucao)) + 1), 2)
                                                               PeriodoLocacao = Format(!DataInicioContrato, "dd/mm/yyyy") & " a " & Format(!DataDevolucao, "dd/mm/yyyy")
                                                               SituacaoLocacao = "DEVOLVIDO"
                                                            Else
                                                                If Not IsNull(!DataEncerramento) Then
                                                                   Unitario = Round((!Valor / 30) * (DateDiff("d", CDate(!DataInicioContrato), CDate(!DataEncerramento)) + 1), 2)
                                                                   TotalMedicao = Round((!Total / 30) * (DateDiff("d", CDate(!DataInicioContrato), CDate(!DataEncerramento)) + 1), 2)
                                                                   PeriodoLocacao = Format(!DataInicioContrato, "dd/mm/yyyy") & " a " & Format(!DataEncerramento, "dd/mm/yyyy")
                                                                   SituacaoLocacao = "ENCERRADO"
                                                                Else
                                                                    Unitario = Round((!Valor / 30) * (DateDiff("d", CDate(!DataInicioContrato), F_LastDateOfMonth(ActiveDateFinal.Text)) + 1), 2)
                                                                    TotalMedicao = Round((!Total / 30) * (DateDiff("d", CDate(!DataInicioContrato), F_LastDateOfMonth(ActiveDateFinal.Text)) + 1), 2)
                                                                    PeriodoLocacao = Format(!DataInicioContrato, "dd/mm/yyyy") & " a " & Format(F_LastDateOfMonth(ActiveDateFinal.Text), "dd/mm/yyyy")
                                                                    If Not IsNull(!Situacao) Then SituacaoLocacao = !Situacao
                                                                End If
                           
                                                            End If
                                                            TotalCalculado = TotalCalculado + TotalMedicao
                                                            SqlView = "Insert into Vendas_OrcamentosFaturasUnificadasEquipamentos (ID_Empresa, ID_OrcamentoFaturaUnificada, ID_Orcamento, Contrato, Codigo, Descricao, Unidade, Quantidade, Unitario, Total, TotalMedicao, PeriodoLocacao, Situacao, FlagDevolvido) " & _
                                                                              "Values " & _
                                                                              "(" & EmpresaID & ", " & IDFatura & ", " & IDOrcamento & ", '" & !Contrato & "', '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "  " & !PATRIMONIO & "', '" & !UnidadeMedida & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(Unitario, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ", " & Replace(Replace(TotalMedicao, ".", ""), ",", ".") & ", '" & PeriodoLocacao & "', '" & SituacaoLocacao & "', " & IIf(!FlagDevolvido, 1, 0) & ")"
                                                           CnnConexao.Execute SqlView

                                                 
                                                   Else
                                                          If !ID_Equipamento > 0 Then
                                                                CnnConexao.Execute "Insert into Vendas_OrcamentosFaturasUnificadasEquipamentos (ID_Empresa, ID_OrcamentoFaturaUnificada, ID_Orcamento, Contrato, Codigo, Descricao, Unidade, Quantidade, Unitario, Total,TotalMedicao, PeriodoLocacao, Situacao, FlagDevolvido) " & _
                                                                                   "Values " & _
                                                                                   "(" & EmpresaID & ", " & IDFatura & ", " & IDOrcamento & ", '" & !Contrato & "', '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "  " & !PATRIMONIO & "', '" & !UnidadeMedida & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ", '" & MSHFlexGrid.TextMatrix(CountFor, 9) & "', '" & MSHFlexGrid.TextMatrix(CountFor, 10) & "', " & IIf(!FlagDevolvido, 1, 0) & ")"
                                                          End If
                                                   End If
                                                   
                                                   .MoveNext
                                              Loop
                                           End If
                                           .Requery
                                           .Close
                                           Set rstTempEquipamentos = Nothing
                                           Set cmdTempEquipamentos = Nothing
                                 End With
                                 Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
                                 Dim rstTempAcessorios As New ADODB.Recordset
                                 Dim cmdTempAcessorios As New ADODB.Command
                                 
                                 Set cmdTempAcessorios.ActiveConnection = CnnConexao
                                     cmdTempAcessorios.CommandText = "SPVendas_ReturnPedidosAcessorios"
                                 Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(.TextMatrix(CountFor, 0), EmpresaID), adCmdStoredProc)
                                 With rstTempAcessorios
                                      If .RecordCount > 0 Then
                                         .MoveLast: .MoveFirst
                                         Do While Not .EOF
                                              If !ID_Acessorio <> vbNullString Then
                                                 If chkFormadeFaturar.Value = 1 Then
                                                      
                                                           If MSHFlexGrid.TextMatrix(CountFor, 9) = "Periodo Total" Then
                                                               Unitario = !Valor
                                                               TotalMedicao = !Total
                                                               TotalCalculado = TotalCalculado + TotalMedicao
                                                           Else
                                                               Unitario = Round((!Valor / 30) * F_OnlyNumbers(MSHFlexGrid.TextMatrix(CountFor, 9)), 2)
                                                               TotalMedicao = Round((!Total / 30) * F_OnlyNumbers(MSHFlexGrid.TextMatrix(CountFor, 9)), 2)
                                                               TotalCalculado = TotalCalculado + TotalMedicao
                                                           End If
                                                           If !Total > 0 Then
                                                                CnnConexao.Execute "Insert into Vendas_OrcamentosFaturasUnificadasEquipamentos (ID_Empresa, ID_OrcamentoFaturaUnificada, ID_Orcamento, Contrato, Codigo, Descricao, Quantidade, Unitario, Total,TotalMedicao, PeriodoLocacao, Situacao, FlagDevolvido) " & _
                                                                                   "Values " & _
                                                                                   "(" & EmpresaID & ", " & IDFatura & ", " & IDOrcamento & ", '" & !Contrato & "', '" & !Codigo & "', '" & !Descricao & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(Unitario, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ", " & Replace(Replace(TotalMedicao, ".", ""), ",", ".") & ", '" & MSHFlexGrid.TextMatrix(CountFor, 9) & "', '" & MSHFlexGrid.TextMatrix(CountFor, 10) & "', " & !FlagDevolvido & ")"
                                                           End If
                                                        
                                                 Else
                                                        If !Total > 0 Then
                                                                CnnConexao.Execute "Insert into Vendas_OrcamentosFaturasUnificadasEquipamentos (ID_Empresa, ID_OrcamentoFaturaUnificada, ID_Orcamento, Contrato, Codigo, Descricao, Quantidade, Unitario, Total, TotalMedicao, PeriodoLocacao, Situacao, FlagDevolvido) " & _
                                                                                   "Values " & _
                                                                                   "(" & EmpresaID & ", " & IDFatura & ", " & IDOrcamento & ", '" & !Contrato & "', '" & !Codigo & "', '" & !Descricao & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ", '" & MSHFlexGrid.TextMatrix(CountFor, 9) & "', '" & MSHFlexGrid.TextMatrix(CountFor, 10) & "', " & !FlagDevolvido & ")"
                                                        End If
                                                 End If
                                             End If
                                             .MoveNext
                                         Loop
                                      End If
                                      .Requery
                                      .Close
                                      Set rstTempAcessorios = Nothing
                                      Set cmdTempAcessorios = Nothing
                                 End With
                                 
                                 'Contratos
                                 CnnConexao.Execute "Insert into Vendas_OrcamentosFaturasUnificadasContratos (ID_Empresa, ID_OrcamentoFaturaUnificada, Contrato, Obra, Periodo, Valor, ID_Pedido, CEI) " & _
                                                    "Values " & _
                                                    "(" & EmpresaID & ", " & IDFatura & ", '" & .TextMatrix(CountFor, 3) & "', '" & .TextMatrix(CountFor, 2) & "', '" & .TextMatrix(CountFor, 11) & "', " & Replace(Replace(.TextMatrix(CountFor, 8), ".", ""), ",", ".") & ", " & .TextMatrix(CountFor, 1) & ", '" & .TextMatrix(CountFor, 13) & "')"


                                 CnnConexao.Execute "Update Vendas_Orcamentos Set " & _
                                                    "  NumeroFatura = '" & IIf(IsNull(axUltimaFatura), vbNullString, axUltimaFatura) & "'" & _
                                                    ", DataFatura = '" & Date & "'" & _
                                                    ", VencimentoFatura = '" & MSHFlexGridPagamento.TextMatrix(1, 1) & "'" & _
                                                    ", FlagFaturaUnificada = true " & _
                                                    ", ID_FaturaUnificada = " & IDFatura & _
                                                    ", CondicoesPagamento = '" & txtCondicoesPagamento.Text & "'" & _
                                                    ", ID_SubGrupo = " & ComboSubGrupo.id & _
                                                    ", ID_Banco  = " & ComboBanco.id & _
                                                    ", ID_NaturezaOperação = " & ComboNaturezaOperacao.id & _
                                                     " Where ID_Orcamento = " & .TextMatrix(CountFor, 0)
                          End If
                   End If
                   
               Next
         End With
         
                 
        'Insere no Financeiro
        SIntegrandoAoFinanceiro
        
        
       CnnConexao.CommitTrans
        
        Sleep 3000
        
        On Error GoTo ErrorReport
        S_Message "Ativando Impressão de Fatura..."
        
        S_RegistraLogErros 0, "Abrindo banco de dados", "Imprimir Fatura"
        
        If rstFaturasUnificadas.RecordCount > 0 Then rstFaturasUnificadas.MoveFirst
        rstFaturasUnificadas.Find "ID_OrcamentoFaturaUnificada = " & IDFatura
        
        If Not rstFaturasUnificadas.EOF Then
                       'Dim CountTable As Long
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing


                        S_Message "Carregando View do Relatório..."
                        If FlagDescricaoUnica Then
                             Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificadaDescricaoUnica.rpt")
                        Else
                             Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificada.rpt")
                        End If

                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                       S_RegistraLogErros 0, "S_ImpPreview", "SGerarFatura"
                       S_ImpPreview

                       S_RegistraLogErros 0, "Location", "SGerarFatura"
                       
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        
                       ' S_RegistraLogErros 0, "pCrystalSubReport", "SGerarFatura"
                       ' Set pCrystalSubReport = pCrystalReport.OpenSubreport("Contratos")
                       ' For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                       '     pCrystalDatabaseTable.Location = IniPathDataBase
                       ' Next
                       
                       'S_RegistraLogErros 0, "RecordSelectionFormula", "SGerarFatura"
                        If FlagDescricaoUnica Then
                                pCrystalReport.RecordSelectionFormula = "{Vendas_OrcamentosFaturasUnificadas.FlagExclusao}=False " & _
                                                                        " and {Vendas_OrcamentosFaturasUnificadas.ID_OrcamentoFaturaUnificada} = " & IDFatura
                                                                        
                        Else
                                pCrystalReport.RecordSelectionFormula = "{Vendas_OrcamentosFaturasUnificadas.FlagExclusao}=False " & _
                                                                         " and {Vendas_OrcamentosFaturasUnificadas.ID_OrcamentoFaturaUnificada} = " & IDFatura & _
                                                                         " and {Vendas_OrcamentosFaturasUnificadasEquipamentos.ID_OrcamentoFaturaUnificada} = " & IDFatura
                        End If
                        S_RegistraLogErros 0, "CRViewerRelatorios", "SGerarFatura"
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        S_RegistraLogErros 0, "ViewReport", "SGerarFatura"
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing

      Else
                        S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      S_EndOFMessage
      
      Unload MSGAlerta
      Exit Sub
      
errorGerarFatura:
        CnnConexao.RollbackTrans

        S_ErroBox "Problemas ao gerar o numero da Fatura. ", _
                  "Verificar em Configuração de Faturamento, o Valor da Ultima Fatura Gerada", _
                  "Validação de Campo..."

       
ErrorReport:
         S_EndOFMessage
End Sub


Private Sub SVisualizarFatura()

           On Error GoTo errorVisualizarFatura
        
           Dim CountFor As Long
           Dim sqlFaturasUnificadas As String
           Dim sqlFaturasUnificadasContratosVisualizacao As String
           Dim axPedidos As String
           Dim axContratos As String
           Dim axValor1 As Double
           Dim axVencimento1 As String
           Dim axValor2 As Double
           Dim axVencimento2 As String
           Dim axValor3 As Double
           Dim axVencimento3 As String
           
           Let sqlFaturasUnificadasContratosVisualizacao = "Select * from Vendas_OrcamentosFaturasUnificadasContratosVisualizacao Order by Contrato"
           Set rstFaturasUnificadasContratosVisualizacao = CreateObject("ADODB.RecordSet")
           Set rstFaturasUnificadasContratosVisualizacao.ActiveConnection = CnnConexao
           rstFaturasUnificadasContratosVisualizacao.Open sqlFaturasUnificadasContratosVisualizacao, , adOpenKeyset, adCmdTable
           
           
           Let sqlFaturasUnificadas = "Select * From Vendas_OrcamentosFaturasUnificadasVisualizacao " & _
                                      "Where (((Vendas_OrcamentosFaturasUnificadasVisualizacao.FlagExclusao)=False) and ((Vendas_OrcamentosFaturasUnificadasVisualizacao.ID_Empresa)=" & EmpresaID & ")) " & _
                                      "order by ID_OrcamentoFaturaUnificadaVisualizacao"


           Set rstFaturasUnificadasVisualizacao = CreateObject("ADODB.RecordSet")
           Set rstFaturasUnificadasVisualizacao.ActiveConnection = CnnConexao
           rstFaturasUnificadasVisualizacao.Open sqlFaturasUnificadas, , adOpenKeyset, adCmdTable
           With rstFaturasUnificadasVisualizacao
                     Rem *** GRAVANDO CABEÇA DO FATURA UNIFICADA ***
                    .AddNew
                    !ID_Empresa = EmpresaID
                    !NumeroFatura = axUltimaFatura
                    !DataFatura = Date
                    !ID_Cliente = CboCliente.id
                    !ID_Obra = CboObra.id
                    !ID_NaturezaOperação = ComboNaturezaOperacao.id
                    !CondicoesPagamento = "28" 'txtCondicoesPagamento.Text
                    !Periodo = ActiveDateInicial.Text & " a " & ActiveDateFinal.Text
                    !TotalFrete = CDbl(IIf(Trim(txtTotalFrete.Text) = vbNullString, "0", txtTotalFrete.Text))
                    !TotalSeguro = CDbl(IIf(Trim(txtTotalSeguro.Text) = vbNullString, "0", txtTotalSeguro.Text))
                    !TotalFatura = IIf(Trim(txtTotalFaturar.Text) = vbNullString, "0", Replace(Replace(txtTotalFaturar.Text, ".", ""), ",", "."))
                   '!Contratos = IIf(Trim(axContratos) = vbNullString, Null, axContratos)
                   '!Pedidos = IIf(Trim(axPedidos) = vbNullString, Null, axPedidos)
                    !DataCadastro = Date
                    .Update
                    .Requery
                    Let IDFatura = CnnConexao.Execute("Select max(ID_OrcamentoFaturaUnificadaVisualizacao) From Vendas_OrcamentosFaturasUnificadasVisualizacao")(0).Value
           End With
           
           Dim IDOrcamento As Long
           Dim axDevolvido As Boolean
           With MSHFlexGrid
               For CountFor = 1 To .Rows - 1
                  
                   If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                          .Col = 1
                           Celula = .TextMatrix(CountFor, 1)
                          .Row = CountFor
                          If .CellBackColor = vbGreen Then
                                 Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
                                 Dim Devolvido As String
                                 IDOrcamento = .TextMatrix(CountFor, 0)
                                 Set cmdTempEquipamentos.ActiveConnection = CnnConexao
                                     cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
                                 Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(.TextMatrix(CountFor, 0), EmpresaID), adCmdStoredProc)
                                 With rstTempEquipamentos
                                           If .RecordCount > 0 Then
                                              .MoveLast: .MoveFirst
                                              Do While Not .EOF
                                                   Unitario = !Valor
                                                   TotalMedicao = !Total
                                                   If !FlagDevolvido Then
                                                       Devolvido = 1
                                                   Else
                                                      Devolvido = 0
                                                   End If
                                                   If chkFormadeFaturar.Value = 1 Then
                                                           If MSHFlexGrid.TextMatrix(CountFor, 9) = "Periodo Total" Then
                                                               Unitario = !Valor
                                                               TotalMedicao = !Total
                                                           Else
                                                               
                                                               Unitario = Round((!Valor / 30) * F_OnlyNumbers(MSHFlexGrid.TextMatrix(CountFor, 9)), 2)
                                                               TotalMedicao = Round((!Total / 30) * F_OnlyNumbers(MSHFlexGrid.TextMatrix(CountFor, 9)), 2)
                                                           End If
                                                               
                                                           CnnConexao.Execute "Insert into Vendas_OrcamentosFaturasUnificadasEquipamentosVisualizacao (ID_Empresa, ID_OrcamentoFaturaUnificada, ID_Orcamento, Contrato, Codigo, Descricao, Unidade, Quantidade, Unitario, Total, TotalMedicao, PeriodoLocacao, FlagDevolvido, Situacao) " & _
                                                                              "Values " & _
                                                                              "(" & EmpresaID & ", " & IDFatura & ", " & IDOrcamento & ", '" & !Contrato & "', '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "  " & !PATRIMONIO & "', '" & !UnidadeMedida & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(Unitario, ".", ""), ",", ".") & ", " & Replace(Replace(TotalMedicao, ".", ""), ",", ".") & ", " & Replace(Replace(TotalMedicao, ".", ""), ",", ".") & ", '" & MSHFlexGrid.TextMatrix(CountFor, 9) & "', " & !FlagDevolvido & ", '" & !Situacao & "')"
                                                 
                                                   Else
                                                           CnnConexao.Execute "Insert into Vendas_OrcamentosFaturasUnificadasEquipamentosVisualizacao (ID_Empresa, ID_OrcamentoFaturaUnificada, ID_Orcamento, Contrato, Codigo, Descricao, Unidade, Quantidade, Unitario, Total,TotalMedicao, PeriodoLocacao, FlagDevolvido, Situacao) " & _
                                                                              "Values " & _
                                                                              "(" & EmpresaID & ", " & IDFatura & ", " & IDOrcamento & ", '" & !Contrato & "', '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "  " & !PATRIMONIO & "', '" & !UnidadeMedida & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(Unitario, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ", '" & MSHFlexGrid.TextMatrix(CountFor, 9) & "', 0, '" & !Situacao & "')"
                                                   End If

                                                   .MoveNext
                                              Loop
                                           End If
                                           .Requery
                                           .Close
                                           Set rstTempEquipamentos = Nothing
                                           Set cmdTempEquipamentos = Nothing
                                 End With
                                 Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
                                 Dim rstTempAcessorios As New ADODB.Recordset
                                 Dim cmdTempAcessorios As New ADODB.Command
                                 
                                 Set cmdTempAcessorios.ActiveConnection = CnnConexao
                                     cmdTempAcessorios.CommandText = "SPVendas_ReturnPedidosAcessorios"
                                 Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(.TextMatrix(CountFor, 0), EmpresaID), adCmdStoredProc)
                                 With rstTempAcessorios
                                      If .RecordCount > 0 Then
                                         .MoveLast: .MoveFirst
                                         Do While Not .EOF
                                            If IsNull(!Codigo) Or IsNull(!Descricao) Then
                                            
                                            Else
                                                 CnnConexao.Execute "Insert into Vendas_OrcamentosFaturasUnificadasEquipamentosVisualizacao (ID_Empresa, ID_OrcamentoFaturaUnificada, ID_Orcamento, Contrato, Codigo, Descricao, Quantidade, Unitario, Total) " & _
                                                                        "Values " & _
                                                                        "(" & EmpresaID & ", " & IDFatura & ", " & IDOrcamento & ", '" & !Contrato & "', '" & !Codigo & "', '" & !Descricao & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                                            End If
                                            .MoveNext
                                         Loop
                                      End If
                                      .Requery
                                      .Close
                                      Set rstTempAcessorios = Nothing
                                      Set cmdTempAcessorios = Nothing
                                 End With
                                 
                                 With rstFaturasUnificadasContratosVisualizacao
                                      .AddNew
                                      !ID_Empresa = EmpresaID
                                      !ID_OrcamentoFaturaUnificada = IDFatura
                                      !Contrato = MSHFlexGrid.TextMatrix(CountFor, 3)
                                      !Obra = MSHFlexGrid.TextMatrix(CountFor, 2)
                                      !Periodo = MSHFlexGrid.TextMatrix(CountFor, 9)
                                      !Valor = Replace(Replace(TotalMedicao, ".", ""), ",", ".")
                                      !ID_Pedido = MSHFlexGrid.TextMatrix(CountFor, 1)
                                      .Update
                                      .Requery
                                 End With

                          End If
                   End If
                   
               Next
          End With

          On Error GoTo ErrorReport
        
        S_Message "Ativando Impressão de Fatura..."
        If rstFaturasUnificadasVisualizacao.RecordCount > 0 Then rstFaturasUnificadasVisualizacao.MoveFirst
        rstFaturasUnificadasVisualizacao.Find "ID_OrcamentoFaturaUnificadaVisualizacao = " & IDFatura
        If Not rstFaturasUnificadasVisualizacao.EOF Then
                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificadaVisualizacao.rpt")
                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = "{Vendas_OrcamentosFaturasUnificadasVisualizacao.FlagExclusao}=False " & _
                                                                " and {Vendas_OrcamentosFaturasUnificadasVisualizacao.ID_OrcamentoFaturaUnificadaVisualizacao} = " & IDFatura & _
                                                                " and {Vendas_OrcamentosFaturasUnificadasEquipamentosVisualizacao.ID_OrcamentoFaturaUnificada} = " & IDFatura
                                       
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing

                        
      Else
              S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      S_EndOFMessage
      Exit Sub
      
errorVisualizarFatura:
        S_ErroBox "Problemas ao gerar o visualização da Fatura. ", _
                  "Verificar se há dados em branco.", _
                  "Validação de Campo..."
ErrorReport:
      S_EndOFMessage
End Sub
Private Function FCalculaValorMedicao() As Double
          Dim CountFor As Integer
          Dim IDOrcamento As Long
          Dim TotalOrcamento As Double
          Dim TotalFrete As Double
          TotalCalculado = 0
          TotalOrcamento = 0
          With MSHFlexGrid
               
               For CountFor = 1 To .Rows - 1
                   
                   If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                          .Col = 1
                           Celula = .TextMatrix(CountFor, 1)
                          .Row = CountFor
                          If .CellBackColor = vbGreen Then
                                 Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
                                 
                                 If .TextMatrix(CountFor, 6) <> vbNullString Then
                                     TotalOrcamento = TotalOrcamento + CDbl(.TextMatrix(CountFor, 8))
                                     TotalFrete = TotalFrete + CDbl(.TextMatrix(CountFor, 6))
                                 End If
                                 IDOrcamento = .TextMatrix(CountFor, 0)
                                 Set cmdTempEquipamentos.ActiveConnection = CnnConexao
                                     cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
                                 Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(.TextMatrix(CountFor, 0), EmpresaID), adCmdStoredProc)
                                 With rstTempEquipamentos
                                           If .RecordCount > 0 Then
                                              .MoveLast: .MoveFirst
                                              If chkFormadeFaturar.Value = 1 Then
                                                 Do While Not .EOF
                                                            If Not IsNull(!DataDevolucao) Then
                                                               TotalCalculado = TotalCalculado + Round((!Total / 30) * (DateDiff("d", CDate(!DataInicioContrato), CDate(!DataDevolucao)) + 1), 2)
                                                            Else
                                                                If Not IsNull(!DataEncerramento) Then
                                                                   TotalCalculado = TotalCalculado + Round((!Total / 30) * (DateDiff("d", CDate(!DataInicioContrato), CDate(!DataEncerramento)) + 1), 2)
                                                                Else
                                                                   TotalCalculado = TotalCalculado + Round((!Total / 30) * (DateDiff("d", CDate(!DataInicioContrato), F_LastDateOfMonth(ActiveDateFinal.Text)) + 1), 2)
                                                                End If
                                                                                               
                                                            End If
                                                           .MoveNext
                                                    Loop
                                              Else
                                                    TotalOrcamento = 0
                                                    'TotalCalculado = 0
                                                    Do While Not .EOF
                                                          ' If MSHFlexGrid.TextMatrix(CountFor, 9) = "Periodo Total" Then
                                                               Unitario = !Valor
                                                               TotalMedicao = !Total
                                                               TotalOrcamento = TotalOrcamento + !Total
                                                               TotalCalculado = TotalCalculado + TotalMedicao
                                                          ' End If
                                                           .MoveNext
                                                    Loop
                                                          'atencao a este valor
                                                           'If !ID_Equipamento > 0 Then
                                                           '     TotalCalculado = TotalCalculado + !Total
                                                          'End If
                                                          
                                                        '   Else
'                                                              Unitario = Round((!Valor / 30) * F_OnlyNumbers(MSHFlexGrid.TextMatrix(CountFor, 9)), 2)
'                                                              TotalMedicao = Round((!Total / 30) * F_OnlyNumbers(MSHFlexGrid.TextMatrix(CountFor, 9)), 2)
'                                                              TotalCalculado = TotalCalculado + TotalMedicao
                                                              'If Not IsNull(!DataDevolucao) Then
                                                              ' Unitario = Round((!Valor / 30) * F_OnlyNumbers(MSHFlexGrid.TextMatrix(CountFor, 9)), 2)
                                                              ' TotalMedicao = Round((!Total / 30) * F_OnlyNumbers(MSHFlexGrid.TextMatrix(CountFor, 9)), 2)
                                                              ' TotalCalculado = TotalCalculado + TotalMedicao
                                                          ' End If
                                                 
                                                  
                                                         
                                              End If
                                                   
                                                   '.MoveNext
                                              'Loop
                                           End If
                                           .Requery
                                           .Close
                                           Set rstTempEquipamentos = Nothing
                                           Set cmdTempEquipamentos = Nothing
                                 End With
                                 Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
                                 Dim rstTempAcessorios As New ADODB.Recordset
                                 Dim cmdTempAcessorios As New ADODB.Command
                                 
                                 Set cmdTempAcessorios.ActiveConnection = CnnConexao
                                     cmdTempAcessorios.CommandText = "SPVendas_ReturnPedidosAcessorios"
                                 Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(.TextMatrix(CountFor, 0), EmpresaID), adCmdStoredProc)
                                 With rstTempAcessorios
                                      If .RecordCount > 0 Then
                                         .MoveLast: .MoveFirst
                                         Do While Not .EOF
                                              If !ID_Acessorio <> vbNullString Then
                                                 If chkFormadeFaturar.Value = 1 Then
                                                      
                                                           If MSHFlexGrid.TextMatrix(CountFor, 9) = "Periodo Total" Then
                                                               Unitario = !Valor
                                                               TotalMedicao = !Total
                                                               TotalCalculado = TotalCalculado + TotalMedicao
                                                           Else
                                                               Unitario = Round((!Valor / 30) * F_OnlyNumbers(MSHFlexGrid.TextMatrix(CountFor, 9)), 2)
                                                               TotalMedicao = Round((!Total / 30) * F_OnlyNumbers(MSHFlexGrid.TextMatrix(CountFor, 9)), 2)
                                                               TotalCalculado = TotalCalculado + TotalMedicao
                                                           End If
                                                        
                                                 Else
                                                        If !Total > 0 Then
                                                                TotalOrcamento = TotalOrcamento + !Total
                                                                TotalCalculado = TotalCalculado + !Total
                                                        End If
                                                 End If
                                             End If
                                             .MoveNext
                                         Loop
                                      End If
                                      .Requery
                                      .Close
                                      Set rstTempAcessorios = Nothing
                                      Set cmdTempAcessorios = Nothing
                                 End With
                                 TotalCalculado = TotalCalculado - CDbl(.TextMatrix(CountFor, 14))
                                 TotalOrcamento = TotalOrcamento - CDbl(.TextMatrix(CountFor, 14))
                                 If .TextMatrix(CountFor, 8) <> "" Then
                                        If Format(.TextMatrix(CountFor, 8), cMaskCurrency) <> Format(TotalOrcamento, cMaskCurrency) Then
                                                   S_ErroBox "Diferença de valores no pedido " & .TextMatrix(CountFor, 1), _
                                                             "Altere o pedido antes de fazer a medição novamente.", _
                                                             "Validação de Faturamento"
                                        End If
                                 End If
                                 
                           End If
                   End If
                   
               Next
         End With
         TotalCalculado = TotalCalculado + TotalFrete
         FCalculaValorMedicao = TotalCalculado
End Function
Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyCancel": SToCancel
        End Select
End Sub

Private Sub STituloGrade()
            With MSHFlexGrid
                       .Clear: .Rows = 2: .Cols = 15: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Pedido": .ColWidth(1) = 800: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Obra": .ColWidth(2) = 4170: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Contrato": .ColWidth(3) = 950: .ColAlignment(3) = flexAlignCenterCenter
                       .Col = 4: .Text = "Inicio": .ColWidth(4) = 1100: .ColAlignment(4) = flexAlignCenterCenter
                       .Col = 5: .Text = "Fim": .ColWidth(5) = 1100: .ColAlignment(5) = flexAlignCenterCenter
                       .Col = 6: .Text = "Frete": .ColWidth(6) = 900: .ColAlignment(6) = flexAlignRightCenter
                       .Col = 7: .Text = "Seguro": .ColWidth(7) = 900: .ColAlignment(7) = flexAlignRightCenter
                       .Col = 8: .Text = "Valor": .ColWidth(8) = 1000: .ColAlignment(8) = flexAlignRightCenter
                       .Col = 9: .Text = "Dias Faturados": .ColWidth(9) = 2540: .ColAlignment(9) = flexAlignLeftCenter
                       .Col = 10: .Text = "Situação": .ColWidth(10) = 1400: .ColAlignment(10) = flexAlignLeftCenter
                       .Col = 11: .Text = "Periodo": .ColWidth(11) = 0
                       .Col = 12: .Text = "Valor Original": .ColWidth(12) = 0
                       .Col = 13: .Text = "CEI": .ColWidth(13) = 0
                       .Col = 14: .Text = "Desconto": .ColWidth(14) = 0
                       .Row = 1: .Col = 2
            End With
End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)
          Select Case Index
                   Case 0: SToExit
                   Case 1
                         If CDbl(txtTotalFaturar.Text) = 0 Then
                              S_ErroBox "Não foi escolhido nenhum pedido para faturar.", _
                                        "Clique nos pedidos que deseja carregar para esta fatura.", _
                                        "Validação de Faturamento"
                              Exit Sub
                         End If
                         If Format(FCalculaValorMedicao, cMaskCurrency) <> Format(CDbl(txtTotalFaturar.Text), cMaskCurrency) Then
                                        S_ErroBox "Valor dos Contratos não bate com o valor a ser faturado. ", _
                                                  "Alterar os contratos escolhidos para a fatura e gerar novamente.", _
                                                  "Validação de Campo..."
                                        Exit Sub
                         End If
                         SFaturaDescricaoUnica
                         FrameFaturar.Visible = True: FrameFaturar.Top = 120: mcroundbuttonMenu(4).Enabled = True:  SGradeCondicoesPagamento: txtCondicoesPagamento.SetFocus
                   Case 2: SCarregarDados
                   Case 3: FrameFaturar.Visible = False: CboCliente.SetFocus
                   Case 4
                        If txtCondicoesPagamento.Text = vbNullString Then
                              S_ErroBox "Não foi definida a condição de pagamento.", _
                                        "Informe a condição de pagamento para esta fatura.", _
                                        "Validação de Faturamento"
                              Exit Sub
                              
                         End If
                         If FlagDescricaoUnica And txtDescricaoFatura.Text = vbNullString Then
                                S_ErroBox "Não foi informado a Descrição da Fatura.", _
                                          "Informe a Descrição da Fatura.", _
                                          "Validação de Faturamento"
                                txtDescricaoFatura.SetFocus
                                Exit Sub
                         
                         
                         End If
                         mcroundbuttonMenu(4).Enabled = False
                         SGerarFatura
                         SToNew
                   Case 5: SVisualizarFatura
                   
         End Select
End Sub

Private Sub MSHFlexGrid_Click()

        Dim Forloop As Integer
        txtTotalFaturar.Text = 0
        txtTotalSeguro.Text = 0
        txtTotalFrete.Text = 0
        With MSHFlexGrid
               For Forloop = 0 To .Cols - 1
                    .Col = Forloop
                    .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                    .CellForeColor = vbBlack 'Muda a Cor da Letra
                    
               Next
        End With
        SSomaPedidosSelecionados

End Sub

Private Sub MSHFlexGridPagamento_DblClick()
       S_ToMarkActiveCell MSHFlexGridPagamento.Col, MSHFlexGridPagamento.Row, MSHFlexGridPagamento
End Sub

Private Sub MSHFlexGridPagamento_KeyPress(KeyAscii As Integer)
                On Error GoTo errMshfDetalhesKeyPress
        
                    With MSHFlexGridPagamento
                         Select Case KeyAscii
                                Case vbKeyUp
                                     S_ToMarkActiveCell .Col, .Row, MSHFlexGridPagamento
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
                                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridPagamento
                                                           .SetFocus
                                                        End If
                                                 End If
                                      End Select
                                  Case vbKeyBack
                                          If .Col = 1 Then
                                             If Trim(.Text) <> vbNullString Then
                                                S_ToMarkActiveCell .Col, .Row, MSHFlexGridPagamento
                                                .Text = vbNullString
                                             End If
                                          End If
                                          If .Col = 1 Then
                                             If Trim(.Text) <> vbNullString Then
                                                S_ToMarkActiveCell .Col, .Row, MSHFlexGridPagamento
                                               .Text = Left(.Text, Len(.Text) - 1)
                                             End If
                                          End If
                                      Case 44
                                           If .Col = 1 Then .Text = .Text + Chr(KeyAscii)
                                      Case 48 To 57
                                            If .Col = 1 Then .Text = .Text + Chr(KeyAscii)
                                            If Val(.TextMatrix(.Row, 1)) > 31 Then .Text = vbNullString
                                            
                                            If Len(.Text) = 2 Then .TextMatrix(.Row, 1) = .TextMatrix(.Row, 1) & "/"
                                            If Len(.Text) = 5 Then .TextMatrix(.Row, 1) = .TextMatrix(.Row, 1) & "/"

                                      Case Else
                                           If .Col = 1 Then .Text = .Text + Chr(KeyAscii)
                                      
                               End Select
                        End With
                        Exit Sub
                        
GoMSHFDetalhes:
               MSHFlexGridPagamento.Col = 2: MSHFlexGridPagamento.Row = 1
               S_ToMarkActiveCell MSHFlexGridPagamento.Col, MSHFlexGridPagamento.Row, MSHFlexGridPagamento
               MSHFlexGridPagamento.SetFocus

               S_EndOFMessage
               Exit Sub

errMshfDetalhesKeyPress:
            S_ErroBox "Erro de digitação. Data ou valor informado errado", _
                      "Houve um erro em alguma celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub


End Sub

Private Sub txtCondicoesPagamento_GotFocus()
        With txtCondicoesPagamento
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCondicoesPagamento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
            SCondicaoDePagamento
            ComboSubGrupo.SetFocus
         End If
End Sub

Private Sub txtCondicoesPagamento_LostFocus()
         txtCondicoesPagamento.BackColor = IniColorLostFocus
         If txtCondicoesPagamento.Text = vbNullString Then txtCondicoesPagamento.Text = 0
End Sub


Private Sub txtObservacao_GotFocus()
         With txtObservacao
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyTab Then mcroundbuttonMenu(4).SetFocus
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

