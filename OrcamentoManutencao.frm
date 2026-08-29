VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Orcamento_Manutencao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Orçamento de Manutenção"
   ClientHeight    =   8700
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   15945
   Icon            =   "OrcamentoManutencao.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8700
   ScaleWidth      =   15945
   Begin VB.Frame FrameGerarFatura 
      Height          =   8055
      Left            =   0
      TabIndex        =   76
      Top             =   10200
      Visible         =   0   'False
      Width           =   15855
      Begin VB.TextBox txtCondicoesPagamento 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   5040
         MaxLength       =   20
         TabIndex        =   77
         ToolTipText     =   "Condições de Pagamento"
         Top             =   1200
         Width           =   3255
      End
      Begin rdActiveDate.ActiveDate actData 
         Height          =   315
         Left            =   5040
         TabIndex        =   78
         Top             =   3120
         Visible         =   0   'False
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   14
         Left            =   8160
         TabIndex        =   79
         ToolTipText     =   "Sair da Fatura"
         Top             =   4440
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1508
         Caption         =   "Sair"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "OrcamentoManutencao.frx":0C9A
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   13
         Left            =   4200
         TabIndex        =   80
         ToolTipText     =   "Confirma Fatura"
         Top             =   4440
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1508
         Caption         =   "Confirma Fatura"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "OrcamentoManutencao.frx":0E8E
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPagamento 
         Height          =   1575
         Left            =   5040
         TabIndex        =   81
         ToolTipText     =   "Grade de Vencimentos. Clique duas vezes para alterar a data de Vencimento"
         Top             =   2400
         Width           =   4590
         _ExtentX        =   8096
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
      Begin SimpleCombo.Combo ComboSubGrupo 
         Height          =   315
         Left            =   5040
         TabIndex        =   82
         ToolTipText     =   "SubGrupo Financeiro"
         Top             =   1560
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
      Begin SimpleCombo.Combo comboCliente 
         Height          =   315
         Left            =   5040
         TabIndex        =   83
         ToolTipText     =   "SubGrupo Financeiro"
         Top             =   840
         Width           =   6255
         _ExtentX        =   11033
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
         Left            =   5040
         TabIndex        =   84
         ToolTipText     =   "Transportadora"
         Top             =   1920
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
      Begin VB.Image ImageFatura 
         Height          =   480
         Left            =   3600
         Picture         =   "OrcamentoManutencao.frx":106D
         Top             =   5640
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Label labOrcamento 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "e um novo lançamento será feito no financeiro."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   960
         Index           =   3
         Left            =   2880
         TabIndex        =   92
         Top             =   6720
         Width           =   8205
      End
      Begin VB.Label labOrcamento 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Ao gerar novamente a fatura anterior será deletada do Financeiro  "
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   360
         Index           =   2
         Left            =   1920
         TabIndex        =   91
         Top             =   6240
         Width           =   10965
      End
      Begin VB.Label labOrcamento 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Este Orçamento já possui Fatura.  "
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   600
         Index           =   1
         Left            =   3840
         TabIndex        =   90
         Top             =   5760
         Width           =   6885
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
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
         Index           =   19
         Left            =   4125
         TabIndex        =   89
         Top             =   840
         Width           =   765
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
         Left            =   2310
         TabIndex        =   88
         Top             =   1200
         Width           =   2580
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
         Left            =   2670
         TabIndex        =   87
         Top             =   1560
         Width           =   2220
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Gerar Fatura de Manutenção"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   360
         Index           =   0
         Left            =   4800
         TabIndex        =   86
         Top             =   240
         Width           =   6045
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
         Left            =   3360
         TabIndex        =   85
         Top             =   1920
         Width           =   1530
      End
   End
   Begin VB.Frame FrameOrcamento 
      Height          =   8055
      Index           =   0
      Left            =   0
      TabIndex        =   31
      Top             =   0
      Width           =   12015
      Begin VB.TextBox txtEmail 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   4800
         MaxLength       =   50
         TabIndex        =   73
         ToolTipText     =   "Observação"
         Top             =   960
         Width           =   3615
      End
      Begin VB.TextBox txtFone 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   72
         Tag             =   "C"
         Top             =   960
         Width           =   2295
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   8400
         Picture         =   "OrcamentoManutencao.frx":1377
         Style           =   1  'Graphical
         TabIndex        =   55
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   8400
         Picture         =   "OrcamentoManutencao.frx":3071
         Style           =   1  'Graphical
         TabIndex        =   54
         Top             =   1320
         Width           =   375
      End
      Begin VB.TextBox txtObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   90
         TabIndex        =   47
         Tag             =   "C"
         Top             =   1320
         Width           =   6735
      End
      Begin VB.TextBox txtCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   90
         TabIndex        =   46
         Tag             =   "C"
         Top             =   240
         Width           =   6735
      End
      Begin VB.TextBox txtGarantia 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   8160
         MaxLength       =   80
         TabIndex        =   45
         ToolTipText     =   "Observação"
         Top             =   2760
         Width           =   2055
      End
      Begin VB.TextBox txtLaudoTecnico 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   660
         Left            =   1680
         MultiLine       =   -1  'True
         TabIndex        =   44
         ToolTipText     =   "Observação"
         Top             =   3480
         Width           =   8535
      End
      Begin VB.TextBox txtAosCuidados 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   43
         Tag             =   "C"
         Top             =   600
         Width           =   6735
      End
      Begin VB.TextBox txtContrato 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   42
         Tag             =   "C"
         Top             =   1680
         Width           =   1575
      End
      Begin VB.TextBox txtCondicaoPagamento 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1680
         MaxLength       =   20
         TabIndex        =   41
         ToolTipText     =   "Observação"
         Top             =   2760
         Width           =   2055
      End
      Begin VB.TextBox txtEquipamento 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1680
         MaxLength       =   255
         TabIndex        =   40
         ToolTipText     =   "Observação"
         Top             =   3120
         Width           =   8535
      End
      Begin VB.TextBox TxtDesconto 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   8280
         MaxLength       =   20
         TabIndex        =   39
         ToolTipText     =   "Valor do Frete"
         Top             =   4200
         Width           =   1785
      End
      Begin VB.TextBox txtPatrimonio 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   6840
         MaxLength       =   20
         TabIndex        =   38
         ToolTipText     =   "Observação"
         Top             =   1680
         Width           =   1575
      End
      Begin VB.CheckBox ChkMaterialTerceiros 
         Caption         =   "Material de Terceiros"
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
         Height          =   375
         Left            =   360
         TabIndex        =   37
         Top             =   4560
         Width           =   2775
      End
      Begin VB.TextBox txtMaodeObra 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1680
         MaxLength       =   20
         TabIndex        =   36
         ToolTipText     =   "Valor do Frete"
         Top             =   4200
         Width           =   1785
      End
      Begin VB.Frame Frame3 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   855
         Left            =   9000
         TabIndex        =   32
         Top             =   120
         Width           =   2895
         Begin VB.TextBox txtFatura 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   34
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
            Top             =   360
            Width           =   975
         End
         Begin VB.TextBox txtDataFatura 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   33
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Fatura"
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
            Index           =   21
            Left            =   120
            TabIndex        =   71
            Top             =   120
            Width           =   645
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data"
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
            Left            =   1680
            TabIndex        =   35
            Top             =   120
            Width           =   465
         End
      End
      Begin SimpleCombo.Combo ComboVendedor 
         Height          =   315
         Left            =   1680
         TabIndex        =   48
         Top             =   2400
         Width           =   6735
         _ExtentX        =   11880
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridOrcamento 
         Height          =   2175
         Left            =   360
         TabIndex        =   49
         ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
         Top             =   5040
         Width           =   11340
         _ExtentX        =   20003
         _ExtentY        =   3836
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   12582912
         BackColorSel    =   16777215
         FocusRect       =   2
         AllowUserResizing=   1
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
      Begin rdActiveDate.ActiveDate actDataRetirada 
         Height          =   315
         Left            =   1680
         TabIndex        =   50
         Top             =   2040
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FontName        =   "MS Sans Serif"
         FontSize        =   9,75
      End
      Begin rdActiveDate.ActiveDate actDataValidade 
         Height          =   315
         Left            =   6870
         TabIndex        =   51
         Top             =   2040
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FontName        =   "MS Sans Serif"
         FontSize        =   9,75
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   11
         Left            =   120
         TabIndex        =   52
         ToolTipText     =   "Imprime a Fatura"
         Top             =   7320
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1085
         Caption         =   "Gerar Fatura"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "OrcamentoManutencao.frx":4D6B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   12
         Left            =   2520
         TabIndex        =   53
         ToolTipText     =   "Consulta a Fatura"
         Top             =   7320
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1085
         Caption         =   "Consultar Fatura"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "OrcamentoManutencao.frx":4F74
         BackColor       =   14215660
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "E-mail:"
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
         Index           =   25
         Left            =   4080
         TabIndex        =   75
         Top             =   960
         Width           =   690
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefone:"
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
         Index           =   23
         Left            =   645
         TabIndex        =   74
         Top             =   960
         Width           =   945
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Patrimonio:"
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
         Index           =   9
         Left            =   5640
         TabIndex        =   70
         Top             =   1680
         Width           =   1110
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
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
         Index           =   7
         Left            =   1020
         TabIndex        =   69
         Top             =   1320
         Width           =   555
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Materiais"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   435
         Index           =   0
         Left            =   -720
         TabIndex        =   68
         Top             =   4560
         Width           =   11400
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Validade:"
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
         Left            =   5835
         TabIndex        =   67
         Top             =   2040
         Width           =   915
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Garantia:"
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
         Index           =   27
         Left            =   7080
         TabIndex        =   66
         Top             =   2760
         Width           =   915
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Laudo Técnico:"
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
         Index           =   17
         Left            =   45
         TabIndex        =   65
         Top             =   3480
         Width           =   1530
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data Retirada:"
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
         Index           =   18
         Left            =   135
         TabIndex        =   64
         Top             =   2040
         Width           =   1440
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contrato Loc.:"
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
         Left            =   120
         TabIndex        =   63
         Top             =   1680
         Width           =   1455
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Aos Cuidados:"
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
         Left            =   165
         TabIndex        =   62
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Vendedor:"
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
         Index           =   15
         Left            =   555
         TabIndex        =   61
         Top             =   2400
         Width           =   1020
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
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
         Index           =   2
         Left            =   810
         TabIndex        =   60
         Top             =   240
         Width           =   765
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cond. Pagto.:"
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
         Index           =   12
         Left            =   195
         TabIndex        =   59
         Top             =   2760
         Width           =   1380
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Equipamento:"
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
         Left            =   225
         TabIndex        =   58
         Top             =   3120
         Width           =   1350
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mão de Obra:"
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
         Index           =   15
         Left            =   240
         TabIndex        =   57
         Top             =   4200
         Width           =   1350
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Desconto:"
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
         Index           =   20
         Left            =   7200
         TabIndex        =   56
         Top             =   4200
         Width           =   1020
      End
   End
   Begin VB.Frame Frame1 
      Height          =   8055
      Left            =   12000
      TabIndex        =   15
      Top             =   0
      Width           =   2295
      Begin VB.TextBox vrtElaborado 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         ForeColor       =   &H00800000&
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   16
         ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
         Top             =   2160
         Width           =   2055
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Data"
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
         Index           =   11
         Left            =   240
         TabIndex        =   30
         Top             =   1080
         Width           =   2055
      End
      Begin VB.Label LabelTotalMateriais 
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
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   120
         TabIndex        =   29
         Top             =   3240
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   " "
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
         Index           =   26
         Left            =   120
         TabIndex        =   28
         Top             =   3840
         Width           =   75
      End
      Begin VB.Line Line2 
         BorderWidth     =   2
         X1              =   0
         X2              =   2280
         Y1              =   2640
         Y2              =   2640
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Elaborado:"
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
         Index           =   13
         Left            =   600
         TabIndex        =   27
         Top             =   1920
         Width           =   1185
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Orçamento Nº:"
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
         Left            =   240
         TabIndex        =   26
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label LabelCodigo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   240
         TabIndex        =   25
         ToolTipText     =   "Número do Orçamento."
         Top             =   480
         Width           =   2055
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Data Atual"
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
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   24
         ToolTipText     =   "Data atual do orçamento."
         Top             =   1440
         Width           =   2070
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mão de Obra"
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
         Index           =   6
         Left            =   120
         TabIndex        =   23
         Top             =   3720
         Width           =   1350
      End
      Begin VB.Label LabelTotalMaoDeObra 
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
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   120
         TabIndex        =   22
         Top             =   3960
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Orçamento"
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
         Index           =   10
         Left            =   120
         TabIndex        =   21
         Top             =   5160
         Width           =   1740
      End
      Begin VB.Label LabelTotalOrcamento 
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
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   120
         TabIndex        =   20
         Top             =   5520
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Materiais"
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
         Index           =   22
         Left            =   120
         TabIndex        =   19
         Top             =   3000
         Width           =   975
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Desconto"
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
         Index           =   24
         Left            =   120
         TabIndex        =   18
         Top             =   4440
         Width           =   1005
      End
      Begin VB.Label LabelDesconto 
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
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   120
         TabIndex        =   17
         Top             =   4680
         Width           =   2010
      End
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
      Left            =   9840
      MaxLength       =   20
      TabIndex        =   14
      Top             =   8280
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox vrtIDOrcamento 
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
      Left            =   8880
      MaxLength       =   20
      TabIndex        =   13
      Top             =   8280
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtAutoElaboracao 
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
      Left            =   10800
      MaxLength       =   20
      TabIndex        =   12
      Top             =   8280
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6735
      Left            =   14400
      ScaleHeight     =   6735
      ScaleWidth      =   1455
      TabIndex        =   0
      Top             =   120
      Width           =   1455
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   960
         TabIndex        =   1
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
         Picture         =   "OrcamentoManutencao.frx":51A5
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   960
         TabIndex        =   2
         ToolTipText     =   "Ir para a último registro"
         Top             =   120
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
         Picture         =   "OrcamentoManutencao.frx":537D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   3
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Relatorio"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "OrcamentoManutencao.frx":5586
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   4
         ToolTipText     =   "Pesquisa  Orçamento de Equipamentos"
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
         Picture         =   "OrcamentoManutencao.frx":5783
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Excluir o  Orçamento de Manutenção"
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
         Picture         =   "OrcamentoManutencao.frx":598C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Gravar ou Alterar um  Orçamento de Manutenção"
         Top             =   3360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Salvar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "OrcamentoManutencao.frx":5B73
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   7
         ToolTipText     =   "Novo Orçamento de Manutenção"
         Top             =   4080
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "OrcamentoManutencao.frx":5CFE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   8
         ToolTipText     =   "Sair do Orçamento de Manutenção"
         Top             =   4920
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "OrcamentoManutencao.frx":5E98
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   9
         ToolTipText     =   "Ir para o primeiro registro"
         Top             =   120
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
         Picture         =   "OrcamentoManutencao.frx":608A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   10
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
         Picture         =   "OrcamentoManutencao.frx":6296
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   10
         Left            =   0
         TabIndex        =   11
         ToolTipText     =   "Enviar  Ordem de Serviço. via e-mail."
         Top             =   5760
         Visible         =   0   'False
         Width           =   1335
         _ExtentX        =   2355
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
         Picture         =   "OrcamentoManutencao.frx":6470
         BackColor       =   14215660
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   13800
      TabIndex        =   93
      Top             =   8160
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
      Picture         =   "OrcamentoManutencao.frx":6D4A
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "OrcamentoManutencao.frx":6F33
      Top             =   8280
      Width           =   5700
   End
End
Attribute VB_Name = "Orcamento_Manutencao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rstOrcamento As New ADODB.Recordset
Dim rstOrcamentoManutencao As New ADODB.Recordset
Dim sqlOrcamento As String
Dim sqlOrcamentoEquipamento As String
Dim IDOrcamento As Long
Dim FlagEquipamentos As Boolean
Dim CountLine As Long
Dim axUltimaFatura As Long
Dim GerouFatura As Boolean
Dim GerarFaturamento As Boolean
Dim aDiaFatura() As Integer
Private Sub SCombos()
                          
        S_Message "Carregando Vendedores"
                  Dim rstCombo As New ADODB.Recordset
                  Dim cmdCombo As New ADODB.Command
                  
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = "Pesquisa_Representante"
                  Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboVendedor.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombo = Nothing
                       Set cmdCombo = Nothing
                  End With
        
        S_Message "Carregando clientes"
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroCliente_Code", "SPVendas_ReturnCadastroCliente")
                  Set rstCombo = cmdCombo.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboCliente.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombo = Nothing
                       Set cmdCombo = Nothing
                  End With
                  
        S_Message "Carregando SubGrupo"
                
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = "SPReturn_TabelaSubGrupo"
                  Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboSubGrupo.DataArray = .GetRows(.RecordCount)
                          
                       End If
                       .Close
                       Set rstCombo = Nothing
                       Set cmdCombo = Nothing
                  End With
                  
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = "Pesquisa_NaturezaOperacao"
                  Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboNaturezaOperacao.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombo = Nothing
                       Set cmdCombo = Nothing
                  End With
                  
        S_EndOFMessage
End Sub

Private Sub SPosicionamento()
         On Error Resume Next
        
          With rstOrcamento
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

Private Sub SToSearchNumber()
          Dim Busca As String

          Let Busca = InputBox("Informe o número do Orçamento que deseja localizar.", "Busca pelo Número do Orçamento.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              With rstOrcamento
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "ID_OrcamentoManutencao=" & Busca
                     If Not .EOF Then
                        SToLoad
                     Else
                         S_ErroBox "Nenhum Orçamento foi encontrado com o número Orçamento.", _
                                   "Refaça a busca ou chame relatórios e verique se existe o Orçamento que procura.", _
                                   "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                           "O que foi informado não é número de Orçamento.", _
                           "Busca cancelada..."
         End If

        S_EndOFMessage
End Sub

Private Sub butTable_Click(Index As Integer)
        With ToolsSensitiveSearchCadastros
            Select Case Index
                   Case 0 'Cliente
                        .PassVarWhoParameters = "Cadastro_Clientes|ID_Cliente/Fantasia/Nome|ID_Cliente/Apelido/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboCliente"
            End Select
            .Show
        End With

        S_EndOFMessage
End Sub
Private Sub SGerarFatura()

        On Error GoTo errorGerarFatura
         
        Dim CountDetalhes As Integer
        
        If ComboNaturezaOperacao.id = 0 Then
             S_ErroBox "Não foi informada a Natureza de Operação. Informe a Natureza de Operação", _
                        "Natureza de Operação", _
                        "Validação de Campo..."
              Exit Sub
        End If
        
        If MSHFlexGridPagamento.TextMatrix(1, 1) = "" Then
              S_ErroBox "Não foram geradas as parcelas da Fatura. Informe as condições de pagamento", _
                        "Gerar as parcelas", _
                        "Validação de Campo..."
              Exit Sub
        End If
        
        If vrtIDOrcamento.Text = "" Then
            S_ErroBox "Para gerar Fatura, o Pedido precisa ser gravado antes", _
                      "Pedido não gravado.", _
                      "Validação de Campo..."
           Exit Sub
        End If
        
        'If Len(Trim(txtFatura.Text)) > 0 Then
        '    S_ErroBox "Este contrato já gerou fatura. Não pode gerar mais de uma fatura.", _
        '              "Fatura Gerada.", _
        '              "Validação de Campo..."
        '    Exit Sub
        'End If
        
        CnnConexao.BeginTrans
        
        'Pega ultima Fatura
        If Len(Trim(txtFatura.Text)) = 0 Then
             Dim rstUltimaFatura As New ADODB.Recordset
             Dim cmdUltimaFatura As New ADODB.Command
             
             Let SqlView = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                   "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
        
             Set rstUltimaFatura = CreateObject("ADODB.RecordSet")
             Set rstUltimaFatura.ActiveConnection = CnnConexao
             rstUltimaFatura.Open SqlView, , adOpenKeyset, adCmdTable
             
             With rstUltimaFatura
                   If .RecordCount > 0 Then
                      .MoveFirst: .MoveLast
                      
                     If Left(EmpresaNome, 2) <> "WG" Then
                            axUltimaFatura = Val(!UltimaFatura) + 1
                            axUltimaFatura = F_Zero(Str(axUltimaFatura), 6)
                            !UltimaFatura = axUltimaFatura
                      Else
                            axUltimaFatura = Val(!UltimaFaturaSemRecolhimento) + 1
                            axUltimaFatura = F_Zero(Str(axUltimaFatura), 6)
                            !UltimaFaturaSemRecolhimento = axUltimaFatura
                      End If
                      .Update
                      .Requery
                    
                      CnnConexao.Execute "Update Eventos_OrcamentosManutencao Set " & _
                                         "NumeroFatura = '" & IIf(IsNull(axUltimaFatura), vbNullString, axUltimaFatura) & "', " & _
                                         "DataFatura = '" & Date & "'," & _
                                         "ID_NaturezaOperacao = " & ComboNaturezaOperacao.id & _
                                         " Where ID_OrcamentoManutencao = " & vrtIDOrcamento.Text


                      Let sqlOrcamento = "Select * From Eventos_OrcamentosManutencao " & _
                                         "Where (((Eventos_OrcamentosManutencao.FlagExclusao)=False) and ((Eventos_OrcamentosManutencao.ID_Empresa)=" & EmpresaID & "))"
                                         
                      Set rstOrcamento = CreateObject("ADODB.RecordSet")
                      Set rstOrcamento.ActiveConnection = CnnConexao
                      rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
                      
                   End If
             End With
             txtFatura.Text = axUltimaFatura
             txtDataFatura.Text = Date
        End If
        
        GerouFatura = True
        
        'carregar os equipamentos e acessorios num só arquivo
        
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstTempEquipamentos As New ADODB.Recordset
         Dim cmdTempEquipamentos As New ADODB.Command
         
         Set cmdTempEquipamentos.ActiveConnection = CnnConexao
             cmdTempEquipamentos.CommandText = "SP_ReturnOrcamentoManutencaoItens"
         Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstTempEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Descricao, Quantidade, Unitario, Total) " & _
                                                "Values " & _
                                                "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & F_ChangerAccent(!Material) & "',  " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!ValorUnitario, ".", ""), ",", ".") & ", " & Replace(Replace(!ValorTotal, ".", ""), ",", ".") & ")"
                            .MoveNext
                   Loop
                End If
                .Requery
                .Close
                Set rstTempEquipamentos = Nothing
                Set cmdTempEquipamentos = Nothing
         End With
         'Atualiza o Cliente em Orcamento de Manutenção
         CnnConexao.Execute "Update Eventos_OrcamentosManutencao set ID_Cliente =  " & comboCliente.id & _
                            " Where ID_OrcamentoManutencao = " & vrtIDOrcamento.Text
          
         
        'grava os dados da Fatura
        CnnConexao.Execute "Delete * from Eventos_OrcamentosManutencaoFaturas " & _
                          "Where ID_OrcamentoManutencao = " & vrtIDOrcamento.Text
                          
        For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
               If MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) <> vbNullString Then
                  Let SqlView = "Insert Into Eventos_OrcamentosManutencaoFaturas (ID_Empresa, ID_OrcamentoManutencao, DataVencimento, Valor, DataCadastro) " & _
                                    "Values " & _
                                    "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) & "', " & Replace(Replace(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0), ".", ""), ",", ".") & ",'" & Date & "')"
                  CnnConexao.Execute (SqlView)
               End If
        Next

        'Insere no Financeiro
        'If GerarFaturamento Then SIntegrandoAoFinanceiro
        SIntegrandoAoFinanceiro
        
        CnnConexao.CommitTrans
        
        S_Message "Ativando Impressão de Fatura..."
        On Error GoTo ErrorReport
       
       If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
       rstOrcamento.Find "ID_OrcamentoManutencao = " & vrtIDOrcamento.Text
       If Not rstOrcamento.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaManutencao.rpt")

                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next

                        pCrystalReport.RecordSelectionFormula = "{Eventos_OrcamentosManutencao.FlagExclusao}=False " & _
                                                                " and {Eventos_OrcamentosManutencao.ID_OrcamentoManutencao} = " & vrtIDOrcamento.Text
                        '                                        " and {Eventos_OrcamentosManutencaoFaturas.ID_Orcamento} = " & vrtIDOrcamento.Text
                                                               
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
      
      mcroundbuttonMenu(13).Enabled = True
      
errorGerarFatura:

         CnnConexao.RollbackTrans
         S_ErroBox "Erro ao gerar a fatura!!!", "Entre em contato com o suporte.", "Gerar Fatura..."


ErrorReport:
      S_EndOFMessage
End Sub

Private Sub SConsultarFatura()
        If Len(Trim(txtFatura.Text)) = 0 Then
            S_ErroBox "Não foi gerado fatura para este Orçamento. Gere a Fatura para depois consulta-la.", _
                      "Fatura Não Gerada.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        
        'carregar os equipamentos e acessorios num só arquivo
        
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstTempMateriais As New ADODB.Recordset
         Dim cmdTempMateriais As New ADODB.Command
         
         Set cmdTempMateriais.ActiveConnection = CnnConexao
             cmdTempMateriais.CommandText = "SP_ReturnOrcamentoManutencaoItens"
         Set rstTempMateriais = cmdTempMateriais.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstTempMateriais
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                              CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Descricao, Quantidade, Unitario, Total) " & _
                                                 "Values (" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Material & "',  " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!ValorUnitario, ".", ""), ",", ".") & ", " & Replace(Replace(!ValorTotal, ".", ""), ",", ".") & ")"
                            .MoveNext
                   Loop
                End If
                .Requery
                .Close
                Set rstTempMateriais = Nothing
                Set cmdTempMateriais = Nothing
         End With
         
         S_Message "Ativando Impressão de Fatura..."
       
         If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
         rstOrcamento.Find "ID_OrcamentoManutencao = " & vrtIDOrcamento.Text
         If Not rstOrcamento.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaManutencao.rpt")

                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next

                        pCrystalReport.RecordSelectionFormula = "{Eventos_OrcamentosManutencao.FlagExclusao}=False " & _
                                                                " and {Eventos_OrcamentosManutencao.ID_OrcamentoManutencao} = " & vrtIDOrcamento.Text
                                                               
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

End Sub



Private Sub SCondicaoDePagamento()
          On Error GoTo ErroScondicao
          Dim NovoValor As Currency
          Dim CountVezes As Integer
          Dim ADataE As Date
          
          If Len(Trim(txtCondicoesPagamento.Text)) = 0 Then txtCondicoesPagamento.Text = 0
          
          If Len(Trim(actDataRetirada.Text)) = 0 Then
                S_ErroBox "Não foi informada a Data de Inicio do Contrato.", _
                          "Informe a data de inicio do contrato.", _
                          "Consistencia de Dados..."
                Exit Sub
          End If
          
          SGradeCondicoesPagamento
          With MSHFlexGridPagamento
               .Row = 1
               If InStr(1, UCase(txtCondicoesPagamento.Text), "VISTA") > 0 Then
                  .TextMatrix(.Row, 0) = Format(LabelTotalOrcamento.Caption, cMaskCurrency)
                  .TextMatrix(.Row, 1) = Format(Date, cMaskDateFour)
                  .TextMatrix(.Row, 2) = F_Week(Format(Date, cMaskDateFour), IniToShowExtenseDate)
               Else
                  'Trazer os dias e quantidade
                  SDiasParaFaturar txtCondicoesPagamento.Text & "/"
                  Let NovoValor = Round(CDbl(LabelTotalOrcamento.Caption) / UBound(aDiaFatura), 2)
                  For CountVezes = 1 To UBound(aDiaFatura)
                      If CountVezes = 1 Then
                         If (NovoValor * UBound(aDiaFatura)) <> CDbl(LabelTotalOrcamento.Caption) Then
                            .TextMatrix(CountVezes, 0) = Format(NovoValor + CDbl(LabelTotalOrcamento.Caption) - (NovoValor * UBound(aDiaFatura)), cMaskCurrency)
                         Else
                            .TextMatrix(CountVezes, 0) = Format(NovoValor, cMaskCurrency)
                         End If
                      Else
                         .TextMatrix(CountVezes, 0) = Format(NovoValor, cMaskCurrency)
                      End If
                      .Col = 1
                      ' Validar a data pelo Feriado
                      ADataE = (CDate(Date) + (aDiaFatura(CountVezes) - 1))
                      Do While True
                               If Is_Holidays(CVDate(ADataE)) Then
                                  If IniHolidayAfter Then
                                     .Text = F_NewDate(ADataE, "+")
                                     Exit Do
                                  ElseIf IniHolidayBefore Then
                                         .Text = F_NewDate(ADataE, "-")
                                         Exit Do
                                  ElseIf IniHolidayToAccept Then
                                         Exit Do
                                  End If
                               ElseIf Is_EndOFWeek(ADataE) Then
                                      If IniHolidayAfter Then
                                         ADataE = F_NewDate(ADataE, "+")
                                      ElseIf IniHolidayBefore Then
                                             ADataE = F_NewDate(ADataE, "-")
                                      ElseIf IniHolidayToAccept Then
                                             Exit Do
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
          mcroundbuttonMenu(13).Enabled = True
          
ErroScondicao:
          S_EndOFMessage
End Sub
Private Sub SIntegrandoAoFinanceiro()

            Dim TipoLancamento As String
            If Left(EmpresaNome, 2) <> "WG" Then
               TipoLancamento = "1"
            Else
               TipoLancamento = "2"
            End If
             
          'se este pedido gerou uma receita, será excluida e lançada novamente
            CnnConexao.Execute "Delete * from Financeiro_Financas Where ID_OrcamentoManutencao = " & vrtIDOrcamento.Text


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
                           .CommandText = "SPInsert_IntegracaoComFinanceiroManutencao"
                           .CommandType = adCmdStoredProc
                           If Trim(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
                              Set parInsetFinanceiro = .CreateParameter("parDataCadastro", adDate, , , Date): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDEstabelecimento", adInteger, , , comboCliente.id): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDEmpresa", adInteger, , , EmpresaID): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDDocumento", adInteger, , , 9): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDocumento", adChar, , 50, txtFatura.Text): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parNotaFiscal", adChar, , 10, txtFatura.Text): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parTipo", adChar, , 5, TipoLancamento): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDSubGrupo", adInteger, , , ComboSubGrupo.id): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parValor", adCurrency, , 12, CDbl(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0))): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDataPrevisao", adDate, , 10, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1)): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDataVencimento", adDate, , 10, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1)): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDataPagamento", adDate, , 10, Null): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDBanco", adInteger, , 10, 0): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parValorPago", adCurrency, , 12, 0): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parObjeto", adChar, , 50, "Manutenção "): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDPedido", adInteger, , 10, vrtIDOrcamento.Text): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parFlagOperacao", adBoolean, , 12, True): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parFlagStatus", adBoolean, , 12, False): .Parameters.Append parInsetFinanceiro
                              .Execute
                          End If
                          Set cmdInsetFinanceiro = Nothing
                          Set parInsetFinanceiro = Nothing
                          End With
                      Next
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



Private Sub actData_GotFocus()
        With actData
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actData_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
                With MSHFlexGridPagamento
                           .TextMatrix(.Row, 1) = actData.Text
                            actData.Visible = False
                           .Col = 2: .SetFocus
                End With
        End If
End Sub

Private Sub actData_LostFocus()
        actData.BackColor = IniColorLostFocus
End Sub

Private Sub actDataRetirada_GotFocus()
            actDataRetirada.BackColor = IniColorGoFocus
End Sub

Private Sub actDataRetirada_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then actDataValidade.SetFocus
End Sub

Private Sub actDataRetirada_LostFocus()
         actDataRetirada.BackColor = IniColorLostFocus
End Sub

Private Sub actDataValidade_GotFocus()
            actDataValidade.BackColor = IniColorGoFocus
End Sub

Private Sub actDataValidade_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then ComboVendedor.SetFocus
End Sub

Private Sub actDataValidade_LostFocus()
         actDataValidade.BackColor = IniColorLostFocus
End Sub

Private Sub ComboCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCondicoesPagamento.SetFocus
End Sub


Private Sub ComboNaturezaOperacao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
             ' GerarFaturamento = IIf(IsNull(ComboNaturezaOperacao.Column(3)), False, ComboNaturezaOperacao.Column(3))
              mcroundbuttonMenu(13).SetFocus
        End If
End Sub

Private Sub ComboSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboNaturezaOperacao.SetFocus
End Sub

Private Sub ComboVendedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtCondicaoPagamento.SetFocus
End Sub

Private Sub CommandButtonTable_Click(Index As Integer)
         Select Case Index
               Case 0
                        With ToolsSensitiveSearchCadastros
                               .PassVarWhoParameters = "Vendas_CadastroObras|ID_Obras/Fantasia/Nome|ID_Obras/Fantasia/Nome|1|2"
                               .PassVarWhoForm = Me.Name
                               .PassVarWhoField = "Obra"
                               .PassVarWhoSql = "SP_ReturnObras"
                               .Show
                        End With
               Case 1
                        With ToolsSensitiveSearchCadastros
                                .PassVarWhoParameters = "Cadastro_Clientes|ID_Cliente/CNPJ/Fantasia/Nome|ID_Cliente/CNPJ/Apelido/Nome|1|2"
                                .PassVarWhoForm = Me.Name
                                .PassVarWhoField = "Cliente"
                                .PassVarWhoSql = "SP_ReturnClientes"
                                .Show
                         End With
        End Select
        S_EndOFMessage
End Sub

Private Sub LabelTotalOrcamento_Change()
      '  mcroundbuttonMenu(7).Enabled = CDbl(LabelTotalOrcamento.Caption) > 0
End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)

        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 14: FrameGerarFatura.Visible = False: txtCliente.SetFocus
               Case 13
                       If MsgBox("Confirma Emissão da Fatura?", _
                                 vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                 "Gerar Fatura...") = vbNo Then GoTo GoSToNaoGerar

               
                        mcroundbuttonMenu(13).Enabled = False
                        SGerarFatura
               Case 12: SConsultarFatura
               Case 11
                        If Len(Trim(txtFatura.Text)) > 0 Then
                              S_ErroBox "Este Orçamento já gerou fatura. Não pode gerar mais de uma fatura.", _
                                        "Fatura Gerada.", _
                                        "Validação de Campo..."
                              Exit Sub
                       Else
                             
                             If vrtIDOrcamento.Text = vbNullString Then
                                    S_ErroBox "Salve o Orçamento antes de gerar a fatura.", _
                                              "Salve o Orçamento.", _
                                              "Validação de Campo..."
                                    Exit Sub
                             End If
                             If txtCondicoesPagamento.Text = vbNullString Then txtCondicoesPagamento.Text = F_OnlyNumbers(TxtCondicaoPagamento.Text)
                             FrameGerarFatura.Visible = True: FrameGerarFatura.Top = 0: SGradeCondicoesPagamento
                             mcroundbuttonMenu(13).Enabled = True
                             
                             If rstOrcamento!ID_Cliente > 0 Then
                                   comboCliente.id = rstOrcamento!ID_Cliente
                                   ImageFatura.Visible = True
                                   labOrcamento(1).Visible = True
                                   labOrcamento(2).Visible = True
                                   labOrcamento(3).Visible = True
                             Else
                                   ImageFatura.Visible = False
                                   labOrcamento(1).Visible = False
                                   labOrcamento(2).Visible = False
                                   labOrcamento(3).Visible = False
                                   
                             End If
                             comboCliente.SetFocus
                       End If
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave
               Case 6: SToCancela
               Case 5: SToSearch
               Case 4: SToReport
               Case 3: SToLastRegister
               Case 2: SToNextRegister
               Case 1: SToPreviousRegister
               Case 0: SToFirstRegister
        End Select
        
GoSToNaoGerar:
        S_EndOFMessage
End Sub

Private Sub MSHFlexGridOrcamento_GotFocus()
        S_ToMarkActiveCell MSHFlexGridOrcamento.Col, MSHFlexGridOrcamento.Row, MSHFlexGridOrcamento
        FlagEquipamentos = True
End Sub

Private Sub MSHFlexGridOrcamento_KeyUp(KeyCode As Integer, Shift As Integer)
          If KeyCode = vbKeyDelete Then
            If MsgBox("Deseja Excluir este Material?", _
                         vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                         "Pedido de Exclusão de Preços") = vbYes Then
               MSHFlexGridOrcamento.RemoveItem MSHFlexGridOrcamento.Row
            End If
         End If

End Sub


Private Sub SCalculoTotalNaGrade()
          Dim pContadorLoop As Currency
          Dim xQuantidade As Integer
          Dim xValor As Currency

          LabelTotalMateriais.Caption = "0,00"
          LabelTotalMaoDeObra.Caption = txtMaodeObra.Text
          LabelDesconto.Caption = TxtDesconto.Text
          LabelTotalOrcamento.Caption = "0,00"
          With MSHFlexGridOrcamento
                For pContadorLoop = 1 To .Rows - 1
                    .TextMatrix(pContadorLoop, 5) = Format((IIf(Trim(.TextMatrix(pContadorLoop, 3)) = vbNullString, 0, .TextMatrix(pContadorLoop, 3)) _
                                                 * IIf(Trim(.TextMatrix(pContadorLoop, 4)) = vbNullString, 0, .TextMatrix(pContadorLoop, 4))), cMaskCurrency)

                    LabelTotalMateriais.Caption = Format(CDbl(LabelTotalMateriais.Caption) + CDbl(.TextMatrix(pContadorLoop, 5)), cMaskCurrency)
                     
                Next
          End With
           
           LabelDesconto.Caption = Format(IIf(IsNull(TxtDesconto.Text), 0, CDbl(TxtDesconto.Text)), cMaskCurrency)
           LabelTotalMaoDeObra.Caption = Format(IIf(IsNull(txtMaodeObra.Text), 0, CDbl(txtMaodeObra.Text)), cMaskCurrency)

           LabelTotalOrcamento.Caption = Format(CDbl(LabelTotalMateriais.Caption) + CDbl(LabelTotalMaoDeObra.Caption) - CDbl(LabelDesconto.Caption), cMaskCurrency)
           
           S_EndOFMessage
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        On Error GoTo errSLastLine

        Let CountLine = 0
        aGrade.SetFocus
       

errSLastLine:
           S_EndOFMessage
End Sub

Private Function F_BuscaNasGrades(argCodigo As String, ColKey As Integer, argGrid As MSHFlexGrid)
        Dim ColunaAtual As Integer
        Dim pContadorLoop As Integer

        With argGrid
               If .Rows > 1 Then
                  .Col = ColKey
                  Let pContadorLoop = 0
                  For pContadorLoop = 1 To .Rows - 2
                       .Row = pContadorLoop
                       If F_Zero(.Text, 5) = F_Zero(argCodigo, 5) Then F_BuscaNasGrades = .Row: Exit Function
                  Next
                  F_BuscaNasGrades = 0
               End If

               Let .Row = .Rows - 1
        End With
End Function

Private Sub SGradeTitulo()
                  With MSHFlexGridOrcamento
                       .Clear: .Rows = 2: .Cols = 6: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Codigo": .ColWidth(1) = 1800: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Descrição": .ColWidth(2) = 5800: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Qtde.": .ColWidth(3) = 900: .ColAlignment(3) = flexAlignRightCenter
                       .Col = 4: .Text = "Valor": .ColWidth(4) = 1400: .ColAlignment(4) = flexAlignRightCenter
                       .Col = 5: .Text = "Total": .ColWidth(5) = 1400: .ColAlignment(5) = flexAlignRightCenter
                       .Row = 1: .Col = 2
                   End With

                  S_EndOFMessage
End Sub


Private Function FOrcamento(argString As String) As Boolean
          Dim Flag As Boolean
          Let Flag = True

          Select Case argString
                 Case "Cliente"
                      If Len(Trim(txtCliente.Text)) = 0 Then
                         S_ErroBox "O Cliente não foi informado.", _
                                   "É necessário informar um cliente para o Orçamento.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                      
                   Case "DataRetirada"
                      If Len(Trim(actDataRetirada.Text)) = 0 Then
                         S_ErroBox "A Data de Retirada não foi informada.", _
                                   "É necessário informar a Data de Retirada para o Orçamento.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                      
                  Case "DataValidade"
                      If Len(Trim(actDataValidade.Text)) = 0 Then
                         S_ErroBox "A Data de Validade não foi informada.", _
                                   "É necessário informar a Data de Validade para o Orçamento.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                  
                  Case "Vendedor"
                      If ComboVendedor.id = 0 Then
                         S_ErroBox "O Vendedor não foi informado.", _
                                   "É necessário informar o Vendedor para o Orçamento.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
          End Select

          If Not Flag Then
             Select Case argString
                    Case "Cliente": txtCliente.SetFocus
                    Case "Vendedor": ComboVendedor.SetFocus
                    Case "DataRetirada": actDataRetirada.SetFocus
                    Case "DataValidade": actDataValidade.SetFocus
                    
            End Select
          End If

          FOrcamento = Flag
          S_EndOFMessage
End Function


Private Sub SToCancela()
        On Error GoTo GoSToExclude

        If Trim(vrtIDOrcamento.Text) = vbNullString Then
           S_ErroBox "Não existe Pedido carregado no momento.", _
                     "Carregue o Pedido que deseja Excluir.", _
                     "Exclusão cancelada..."
           GoTo GoSToExclude
        End If

        If MsgBox("Deseja realmente Excluir este Orçamento?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

         S_Message "Excluindo registro..."
                   With rstOrcamento
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_OrcamentoManutencao=" & vrtIDOrcamento.Text
                        If Not .EOF Then
                           !FlagExclusao = True
                           !LoginExclusao = pUsuarioLogado
                           !DataExclusao = Date
                           !HoraExclusao = time
                           .Update
                           .Requery

                           S_Message "Marcando para exclusao todos os itens"
                                  CnnConexao.Execute "Update Eventos_OrcamentosManutencaoItens " & _
                                                     "Set Eventos_OrcamentosManutencaoItens.FlagExclusao=False " & _
                                                     "Where Eventos_OrcamentosManutencaoItens.ID_OrcamentoManutencao=" & vrtIDOrcamento.Text
                                                     
                                   MsgBox "Exclusão concluida com sucesso.", vbExclamation, "Exclusão!"
                                  
                                  SToLoad
                         End If
                    End With

GoSToExclude:
             S_EndOFMessage
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchPedidos
                 .PassVarWhoForm = Me.Name
                 .PassVarWhoField = "txtAutomatico"
                 .PassVarWhoSql = "Pesquisa_OrcamentosManutencao"
                  .Show
        End With
        S_EndOFMessage
End Sub

Private Sub SToReport()
          Dim WhatReport As String

          S_Message "Verificando existencia da estrutura do relatório"
                    WhatReport = IniPathStructureReport & "rptOrcamentosManutencao.rpt"
                    If Dir(WhatReport) = vbNullString Then
                       S_ErroBox "Não foi localizado o arquivo de Estrutura do relatório no caminho: " & IniPathStructureReport, _
                                 "Vá a configuração do seu sistema na Aba Caminhos, informe quem que pasta estão os relatórios.", _
                                 "Validação de relatório"
                       S_EndOFMessage
                       Exit Sub
                    End If

                    If Val(LabelCodigo.Caption) = 0 Then
                        S_ErroBox "Nenhum pedido foi escolhido para impressão.", _
                                  "Escolha um pedido para iniciar a impressão.", _
                                  "Validação para impressão."
                                   Exit Sub
                    End If

          S_Message "Procura o  Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(WhatReport)
                     Set pCrystalSubReport = pCrystalReport.OpenSubreport("OrcamentoManutencaoItens")
                    For Each pCrystalDatabaseTable In pCrystalSubReport.Database.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next
                    S_ImpPreview

                    pCrystalReport.RecordSelectionFormula = "{Eventos_OrcamentosManutencao.FlagExclusao}=False " & _
                                                            " and {Eventos_OrcamentosManutencao.ID_OrcamentoManutencao} = " & vrtIDOrcamento.Text
                    pCrystalReport.FormulaFields.GetItemByName("ParameterMarketing").Text = "'" & IniReportParameterMarketing & "'"
                    pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & IniReportParameterObservation & "'"
                    pCrystalReport.FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", "'False'")
                    
          S_Message "Localizando base de dados para relatório..."
                    For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next

           ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
           ToolsIimpression.CRViewerRelatorios.ViewReport
           Set pCrystalReport = Nothing
           Set pCrystalDatabase = Nothing
           Set pCrystalDatabaseTables = Nothing
           Set pCrystalSubReport = Nothing


           S_EndOFMessage
End Sub

Private Sub SToLastRegister()
        If F_MoveRegister(rstOrcamento, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_MoveRegister(rstOrcamento, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
       If F_MoveRegister(rstOrcamento, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_MoveRegister(rstOrcamento, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToLoad()
         On Error GoTo GoSToLoad

         SToNew

         Rem *** CARREGANDO CABEÇA DO ORÇAMENTO ***
         With rstOrcamento
                If .RecordCount = 0 Then GoTo GoSToLoad

                S_Message "Cabeça do Orcamento..."
                        LabelCodigo.Caption = F_Zero(CStr(!ID_OrcamentoManutencao), 5)
                        vrtIDOrcamento.Text = !ID_OrcamentoManutencao
                        IDOrcamento = !ID_OrcamentoManutencao
                        ComboVendedor.id = !ID_Vendedor
                        If Not IsNull(!Cliente) Then txtCliente.Text = !Cliente
                        If Not IsNull(!AosCuidados) Then txtAosCuidados.Text = !AosCuidados
                        If Not IsNull(!Telefone) Then txtFone.Text = !Telefone
                        If Not IsNull(!email) Then txtEmail.Text = !email
                        If Not IsNull(!Contrato) Then txtContrato.Text = !Contrato
                        If Not IsNull(!DataRetirada) Then actDataRetirada.Text = !DataRetirada
                        If Not IsNull(!Obra) Then txtObra.Text = !Obra
                        If Not IsNull(!DataValidade) Then actDataValidade.Text = !DataValidade
                        If Not IsNull(!NumeroFatura) Then txtFatura.Text = !NumeroFatura
                        If Not IsNull(!DataFatura) Then txtDataFatura.Text = !DataFatura
                        If Not IsNull(!Garantia) Then txtGarantia.Text = !Garantia
                        If Not IsNull(!PATRIMONIO) Then txtPatrimonio = !PATRIMONIO
                        If Not IsNull(!CondicaoFaturamento) Then TxtCondicaoPagamento.Text = !CondicaoFaturamento
                        If Not IsNull(!Elaborado) Then vrtElaborado.Text = !Elaborado
                        If Not IsNull(!Equipamento) Then txtEquipamento.Text = !Equipamento
                        If Not IsNull(!LaudoTecnico) Then txtLaudoTecnico.Text = !LaudoTecnico
                        If Not IsNull(!TotalMateriais) Then LabelTotalMateriais.Caption = Format(!TotalMateriais, cMaskCurrency)
                        If Not IsNull(!TotalOrcamento) Then LabelTotalOrcamento.Caption = Format(!TotalOrcamento, cMaskCurrency)
                        If Not IsNull(!ValorMaodeObra) Then txtMaodeObra.Text = Format(!ValorMaodeObra, cMaskCurrency)
                        If Not IsNull(!ValorDesconto) Then TxtDesconto.Text = Format(!ValorDesconto, cMaskCurrency)
                        If Not IsNull(!FlagMateriaisTerceiros) Then ChkMaterialTerceiros.Value = IIf(!FlagMateriaisTerceiros, 1, 0)
                        If Not IsNull(!DataCadastro) Then LabelOrcamento(8).Caption = !DataCadastro
                        
         End With

         Rem *** CARREGANDO ITENS DO ORÇAMENTO ***
         Dim rstMateriais As New ADODB.Recordset
         Dim cmdMateriais As New ADODB.Command
         
         Set cmdMateriais.ActiveConnection = CnnConexao
             cmdMateriais.CommandText = "SP_ReturnOrcamentoManutencaoItens"
         Set rstMateriais = cmdMateriais.Execute(, vrtIDOrcamento.Text, adCmdStoredProc)
         With rstMateriais
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   
                   Do While Not .EOF
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 2) = IIf(IsNull(!Material), vbNullString, !Material)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 3) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 4) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 5) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                            .MoveNext
                            MSHFlexGridOrcamento.AddItem vbNullString
                   Loop
                End If
                .Close
                Set rstMateriais = Nothing
                Set cmdMateriais = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridOrcamento
        
         SCalculoTotalNaGrade
        
         txtCliente.SetFocus

GoSToLoad:
         S_EndOFMessage
End Sub

Private Sub SToSave()
        On Error GoTo GoSToSave
        
        Dim CountDetalhes As Integer
        S_Message "Consistencia dos dados..."
                 If Not FOrcamento("Cliente") Then GoTo GoSToSave
                 If Not FOrcamento("Obra") Then GoTo GoSToSave
                 If Not FOrcamento("DataRetirada") Then GoTo GoSToSave
                 If Not FOrcamento("DataValidade") Then GoTo GoSToSave
                 If Not FOrcamento("Vendedor") Then GoTo GoSToSave

        S_Message "Gravando"
                  With rstOrcamento
                       If Trim(vrtIDOrcamento.Text) = vbNullString Then
                          .AddNew
                       Else
                          .Find "ID_OrcamentoManutencao=" & vrtIDOrcamento.Text
                          If Not .EOF Then
                             If MsgBox("Orçamento de manutenção já Cadastrado!" & vbCrLf & _
                                "Deseja realmente alterar?", _
                                vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                "Pedido de Alteração.") = vbNo Then GoTo GoSToSave
                             End If
                           End If
                           

                           Rem *** GRAVANDO CABEÇA DO ORÇAMENTO ***
                           !ID_Empresa = EmpresaID
                           !ID_Vendedor = ComboVendedor.id
                           !Cliente = IIf(IsNull(txtCliente.Text), vbNullString, txtCliente.Text)
                           !AosCuidados = IIf(IsNull(txtAosCuidados.Text), vbNullString, txtAosCuidados.Text)
                           !Telefone = IIf(IsNull(txtFone.Text), vbNullString, txtFone.Text)
                           !email = IIf(IsNull(txtEmail.Text), vbNullString, txtEmail.Text)
                           !Contrato = IIf(IsNull(txtContrato.Text), vbNullString, txtContrato.Text)
                           !DataRetirada = IIf(IsNull(actDataRetirada.Text), vbNullString, actDataRetirada.Text)
                           !PATRIMONIO = IIf(IsNull(txtPatrimonio.Text), vbNullString, txtPatrimonio.Text)
                           !Elaborado = pUsuarioLogado
                           !Obra = IIf(IsNull(txtObra.Text), vbNullString, txtObra.Text)
                           !DataValidade = IIf(IsNull(actDataValidade.Text), vbNullString, actDataValidade.Text)
                           !Garantia = IIf(IsNull(txtGarantia.Text), vbNullString, txtGarantia.Text)
                           !CondicaoFaturamento = IIf(IsNull(TxtCondicaoPagamento.Text), vbNullString, TxtCondicaoPagamento.Text)
                           !Equipamento = IIf(IsNull(txtEquipamento.Text), vbNullString, txtEquipamento.Text)
                           !LaudoTecnico = IIf(IsNull(txtLaudoTecnico.Text), vbNullString, txtLaudoTecnico.Text)
                           !ID_NaturezaOperacao = ComboNaturezaOperacao.id
                           
                           !TotalMateriais = CDbl(IIf(Trim(LabelTotalMateriais.Caption) = vbNullString, "0", LabelTotalMateriais.Caption))
                           !ValorMaodeObra = CDbl(IIf(Trim(LabelTotalMaoDeObra.Caption) = vbNullString, "0", LabelTotalMaoDeObra.Caption))
                           !ValorDesconto = CDbl(IIf(Trim(LabelDesconto.Caption) = vbNullString, "0", LabelDesconto.Caption))
                           !TotalOrcamento = CDbl(IIf(Trim(LabelTotalOrcamento.Caption) = vbNullString, "0", LabelTotalOrcamento.Caption))
                           !FlagMateriaisTerceiros = IIf(ChkMaterialTerceiros.Value, 1, 0)
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           If Len(Trim(txtDataFatura.Text)) > 0 Then !DataFatura = IIf(IsNull(txtDataFatura.Text), vbNullString, txtDataFatura.Text)
                           If Len(Trim(txtFatura.Text)) > 0 Then !NumeroFatura = IIf(IsNull(txtFatura.Text), vbNullString, txtFatura.Text)
                           
                           .Update
                           Let IDOrcamento = !ID_OrcamentoManutencao
                           vrtIDOrcamento.Text = !ID_OrcamentoManutencao
                       'End If
                     End With

                     Rem *** ITEM DO ORÇAMENTO **************************
                       S_Message "Marcando para exclusao todos os itens"
                                 CnnConexao.Execute "Delete * from Eventos_OrcamentosManutencaoItens " & _
                                                    "Where Eventos_OrcamentosManutencaoItens.ID_OrcamentoManutencao=" & IDOrcamento

                       S_Message "Gravando os detalhes do Pedido"
                                With MSHFlexGridOrcamento
                                     For CountDetalhes = 1 To .Rows - 1
                                         If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Or Trim(.TextMatrix(CountDetalhes, 2)) <> vbNullString Then
                                               rstOrcamentoManutencao.AddNew
                                               rstOrcamentoManutencao!ID_Empresa = EmpresaID
                                               rstOrcamentoManutencao!ID_OrcamentoManutencao = IDOrcamento
                                               rstOrcamentoManutencao!Codigo = .TextMatrix(CountDetalhes, 1)
                                               rstOrcamentoManutencao!Material = .TextMatrix(CountDetalhes, 2)
                                               rstOrcamentoManutencao!quantidade = .TextMatrix(CountDetalhes, 3)
                                               rstOrcamentoManutencao!ValorUnitario = CDbl(.TextMatrix(CountDetalhes, 4))
                                               rstOrcamentoManutencao!ValorTotal = CDbl(.TextMatrix(CountDetalhes, 5))
                                               If IsNull(rstOrcamentoManutencao!DataCadastro) Then rstOrcamentoManutencao!DataCadastro = Date
                                               rstOrcamentoManutencao.Update
                                            End If
                                        Next
                                 End With
                        Rem ***********************************************
                      
                        MsgBox "Orçamento de Manutenção Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                        SToNew
                        rstOrcamento.MoveLast
                        SToLoad
GoSToSave:
        S_EndOFMessage
End Sub

Private Sub SToNew()
       
        On Error GoTo errGoSToNew

        Dim Controles As Control
        
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.id = 0
        Next
        txtFatura.Text = vbNullString
        actDataRetirada.Text = vbNullString
        actDataValidade.Text = vbNullString
        TxtDesconto.Text = "0,00"
        txtMaodeObra.Text = "0,00"
        GerouFatura = False
        LabelOrcamento(8).Caption = Date
        LabelCodigo.Caption = "00"
        LabelTotalMaoDeObra = "0,00"
        LabelTotalMaoDeObra.Caption = "0,00"
        LabelDesconto.Caption = "0,00"
        LabelTotalMateriais.Caption = "0,00"
        LabelTotalOrcamento.Caption = "0,00"

        SGradeTitulo

        txtCliente.SetFocus
errGoSToNew:
    S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub MSHFlexGridOrcamento_Click()
          With MSHFlexGridOrcamento
                 If .Col = 2 Then
                    ' SCallMeMSHFlexGrid 0
                 Else
                     S_ToMarkActiveCell MSHFlexGridOrcamento.Col, MSHFlexGridOrcamento.Row, MSHFlexGridOrcamento
                     'SCorPelaRequisicaoItens
                 End If
          End With
End Sub

Private Sub MSHFlexGridOrcamento_DblClick()

        With MSHFlexGridOrcamento
             .Col = 0: Let SqlView = .Text
             .Col = 2: Let SqlView = SqlView & " - " & .Text
             If Len(Trim(.Text)) = 0 Then
                MsgBox "Não há informações nesta linha. Escolha uma linha com dados para exluir.", vbCritical, "Verificação de Dados"
                Exit Sub
             End If
             If txtFatura.Text <> vbNullString Then
                S_ErroBox "Orçamento Faturado não pode ser alterado.", _
                          "Equipamento não pode ser excluido.", _
                          "Validação de Campo..."
                Exit Sub
             End If
             If MsgBox(SqlView & vbCrLf & vbCrLf & "Deseja Realmente EXCLUIR este Material da Grade?" & vbCrLf & vbCrLf & "Atenção: Este equipamento ficará livre para Locação.", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridOrcamento

             S_Message "Excluido da grade..."
                    'remove a linha
                    .RemoveItem .Row
                    .AddItem vbNullString
                    
             SCalculoTotalNaGrade
        End With

GoMSHFlexGridOrcamento:
                        S_EndOFMessage
End Sub

Private Sub MSHFlexGridOrcamento_KeyPress(KeyAscii As Integer)
       
          On Error GoTo errMshfDetalhesKeyPress
      
          Dim Axcont As Integer
          Dim CelulaAnterior As Integer
          Dim EquipaAnt As String
          Dim EquipamentoLancado As Boolean
          Dim QuantidadeXValor As Currency
          Dim Cmd As New ADODB.Command

          With MSHFlexGridOrcamento
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                  Case 1 'Codigo do Equipamento
                                        S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                        'If Trim(.Text) = vbNullString Then
                                           'With MSHFlexGridAcessorios
                                          '      .Col = 1: .SetFocus
                                           'End With
                                        'Else
                                           .Col = 2
                                        'End If
                                    Case 2 'Equipamento
                                        S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                        If Trim(.Text) = vbNullString Then
                                           'With MSHFlexGridAcessorios
                                          '      .Col = 1: .SetFocus
                                           'End With
                                        Else
                                           .Col = 3
                                        End If
                                    Case 3 'Quantidade
                                           If Trim(.Text) = vbNullString Then .Text = 1
                                           .Col = 4
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 4 'Valor Unitario
                                           If Trim(.Text) = vbNullString Then .Text = "0,00"
                                           If Trim(.Text) = vbNullString Then
                                              S_ErroBox "Não foi informado o valor do Material.", _
                                                        "Informe o valor do Material.", _
                                                        "Validações de Campos"
                                              .Col = 4: .SetFocus
                                           Else
                                              .TextMatrix(.Row, 4) = Format(.TextMatrix(.Row, 4), cMaskCurrency)
                                              .TextMatrix(.Row, 5) = Format((IIf(Trim(.TextMatrix(.Row, 3)) = vbNullString, 0, .TextMatrix(.Row, 3)) _
                                                                    * IIf(Trim(.TextMatrix(.Row, 4)) = vbNullString, 0, .TextMatrix(.Row, 4))), cMaskCurrency)
                                              
                                              .Col = 5
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           End If
                                    
                                    Case 5 'Total
                                           .TextMatrix(.Row, 5) = Format((IIf(Trim(.TextMatrix(.Row, 3)) = vbNullString, 0, .TextMatrix(.Row, 3)) _
                                                                 * IIf(Trim(.TextMatrix(.Row, 4)) = vbNullString, 0, .TextMatrix(.Row, 4))), cMaskCurrency)
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           .AddItem vbNullString
                                           If .Row + 1 = .Rows Then
                                              .Row = .Rows - 1
                                           Else
                                              .Row = .Row + 1
                                           End If
                                               
                                           SCalculoTotalNaGrade
                                           SLastLine MSHFlexGridOrcamento
                                           S_ToMarkActiveCell MSHFlexGridOrcamento.Col, MSHFlexGridOrcamento.Row, MSHFlexGridOrcamento
                                           .Col = 1: .SetFocus
                                   End Select
                           Case vbKeyBack
                                If .Col = 1 Or .Col = 2 Then
                                   If Trim(.Text) <> vbNullString Then
                                      'S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                      .Text = Left(.Text, Len(.Text) - 1)
                                   End If
                                End If
                                If .Col = 3 Or .Col = 4 Or .Col = 5 Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                   .Text = vbNullString
                                End If
                           Case 44
                                If .Col = 1 Or .Col = 2 Or .Col = 3 Or .Col = 4 Then .Text = .Text + Chr(KeyAscii)
                           Case Else
                                If .Col = 1 Or .Col = 2 Then
                                   .Text = .Text + Chr(KeyAscii)
                                Else
                                   If .Col = 3 Or .Col = 4 Or .Col = 5 Then
                                      If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                                   End If
                                End If
                 End Select
            End With
            'SCorPelaRequisicaoItens

            Exit Sub

errMshfDetalhesKeyPress:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro na celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub
End Sub


Private Sub MSHFlexGridOrcamento_LostFocus()
        FlagEquipamentos = False
End Sub

Private Sub MSHFlexGridPagamento_Click()
        With MSHFlexGridPagamento
                .Col = 1
                S_ToMarkActiveCell .Col, .Row, MSHFlexGridPagamento
                actData.Visible = True
                actData.Text = .Text
                actData.Top = .Top + (.CellTop - 10)
                actData.Left = .Left + (.CellLeft - 30)
                actData.Height = (.CellHeight + 10)
                actData.Width = .CellWidth
                actData.SetFocus
        End With
End Sub

Private Sub MSHFlexGridPagamento_KeyPress(KeyAscii As Integer)
     
          On Error GoTo errMshfDetalhesKeyPress
      
          Dim Axcont As Integer
          Dim CelulaAnterior As Integer

          With MSHFlexGridPagamento
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 0 'Valor
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridPagamento
                                           actData.Visible = True
                                           actData.Top = .Top + (.CellTop - 10)
                                           actData.Left = .Left + (.CellLeft - 30)
                                           actData.Height = (.CellHeight + 10)
                                           actData.Width = .CellWidth
                                           actData.SetFocus
                                    Case 1 'Data
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridPagamento
                                    Case 2 'dia da Semana
                                    
                               End Select
                           Case vbKeyBack
                                If .Col = 2 Then
                                   If Trim(.Text) <> vbNullString Then
                                      S_ToMarkActiveCell .Col, .Row, MSHFlexGridPagamento
                                      .Text = Left(.Text, Len(.Text) - 1)
                                   End If
                                End If
                                If .Col = 2 Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridPagamento
                                   .Text = vbNullString
                                End If
                           Case 44
                                If .Col = 2 Then .Text = .Text + Chr(KeyAscii)
                           Case Else
                                If .Col = 2 Then
                                   .Text = .Text + Chr(KeyAscii)
                                Else
                                   If .Col = 2 Then
                                      If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                                   End If
                                End If
                 End Select
            End With
            'SCorPelaRequisicaoItens

            Exit Sub

errMshfDetalhesKeyPress:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro na celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Busca pelo Pedido..."
                   If Trim(txtAutomatico.Text) <> vbNullString Then
                      With rstOrcamento
                           If .RecordCount > 0 Then .MoveFirst
                              .Find "ID_OrcamentoManutencao=" & txtAutomatico.Text
                              If Not .EOF Then SToLoad
                      End With
                    End If

        S_EndOFMessage
End Sub

Private Sub txtCliente_GotFocus()
        With txtCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtAosCuidados.SetFocus
End Sub

Private Sub txtCliente_LostFocus()
        txtCliente.BackColor = IniColorLostFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
                  
               Case vbKeyF4: SToReport
               Case vbKeyF5
                    If Shift = 1 Then
                       SToSearchNumber
                    Else
                       SToSearch
                    End If
               Case vbKeyF6: SToCancela
               Case vbKeyF7: SToSave
               Case vbKeyF8: SToNew
               Case vbKeyEscape: SToExit
               Case vbKeyHome: If Shift = 1 Then SToNextRegister
               Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
               Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
               Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
        End Select
End Sub

Private Sub Form_Load()
    
        On Error GoTo errGoForm_Load

        S_Message "Acionando Janela de Pedidos..."
                  Let VersaoWin = "V1.0.0.0 - Orçamentos de Manutenção"
                  Me.Left = (HBSLoc.Width - Me.Width) / 2
                  Me.Top = 60
                  Me.Caption = VersaoWin
                  
                  S_BackColor Me
                  vrtElaborado.BackColor = RGB(192, 223, 239)
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Eventos_OrcamentosManutencao") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Eventos_OrcamentosManutencaoItens") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let sqlOrcamento = "Select * From Eventos_OrcamentosManutencao " & _
                                     "Where (((Eventos_OrcamentosManutencao.FlagExclusao)=False) and ((Eventos_OrcamentosManutencao.ID_Empresa)=" & EmpresaID & ")) " & _
                                     "order by ID_OrcamentoManutencao"

                  Let sqlOrcamentoEquipamento = "Select * From Eventos_OrcamentosManutencaoItens " & _
                                                "Where (((Eventos_OrcamentosManutencaoItens.FlagExclusao)=False) and ((Eventos_OrcamentosManutencaoItens.ID_Empresa)=" & EmpresaID & "))"

        S_Message "Abrindo o arquivo de Pedidos..."
                  Set rstOrcamento = CreateObject("ADODB.RecordSet")
                  Set rstOrcamento.ActiveConnection = CnnConexao
                      rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable

        S_Message "Abrindo o arquivo de Pedidos Equipamentos..."
                  Set rstOrcamentoManutencao = CreateObject("ADODB.RecordSet")
                  Set rstOrcamentoManutencao.ActiveConnection = CnnConexao
                      rstOrcamentoManutencao.Open sqlOrcamentoEquipamento, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  S_ShotCutKeyBaseboard rstOrcamento.AbsolutePosition, rstOrcamento.RecordCount, Me
                  SGradeTitulo
                  
        S_Message "Carregar combos"
                  SCombos
    
        S_Message "Posicionamento de registro..."
                  SPosicionamento
                  SToNew
                  txtCliente.SetFocus
        S_EndOFMessage
        Exit Sub

GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            Exit Sub

errGoForm_Load:
        S_EndOFMessage
        
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
         On Error Resume Next
        rstOrcamento.Close
        Set rstOrcamento = Nothing
        rstOrcamentoManutencao.Close
        Set rstOrcamentoManutencao = Nothing
End Sub


Private Sub TxtCondicaoPagamento_GotFocus()
         With TxtCondicaoPagamento
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub TxtCondicaoPagamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtGarantia.SetFocus
End Sub

Private Sub TxtCondicaoPagamento_LostFocus()
        TxtCondicaoPagamento.BackColor = IniColorLostFocus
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
End Sub

Private Sub txtContrato_GotFocus()
         With txtContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtPatrimonio.SetFocus
End Sub

Private Sub txtContrato_LostFocus()
        txtContrato.BackColor = IniColorLostFocus
End Sub
Private Sub TxtDesconto_GotFocus()
          With TxtDesconto
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub TxtDesconto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               With MSHFlexGridOrcamento
                    .Col = 1: .SetFocus
                End With
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub TxtDesconto_LostFocus()
        If TxtDesconto.Text <> vbNullString Then TxtDesconto.Text = Format(TxtDesconto.Text, cMaskCurrency)
        SCalculoTotalNaGrade
        TxtDesconto.BackColor = IniColorLostFocus
End Sub

Private Sub txtEmail_GotFocus()
        With txtEmail
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             txtObra.SetFocus
        Else
             KeyAscii = Asc(LCase$(Chr$(KeyAscii)))
        End If
End Sub

Private Sub txtEmail_LostFocus()
        txtEmail.BackColor = IniColorLostFocus
End Sub

Private Sub txtEquipamento_GotFocus()
          With txtEquipamento
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtEquipamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtLaudoTecnico.SetFocus
End Sub

Private Sub txtEquipamento_LostFocus()
        txtEquipamento.BackColor = IniColorLostFocus
End Sub


Private Sub txtFone_GotFocus()
         With txtFone
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtFone_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEmail.SetFocus
End Sub

Private Sub txtFone_LostFocus()
        txtFone.BackColor = IniColorLostFocus
End Sub

Private Sub txtGarantia_GotFocus()
        With txtGarantia
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtGarantia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEquipamento.SetFocus
End Sub

Private Sub txtGarantia_LostFocus()
        txtGarantia.BackColor = IniColorLostFocus
End Sub

Private Sub txtLaudoTecnico_GotFocus()
          With txtLaudoTecnico
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtLaudoTecnico_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtMaodeObra.SetFocus
End Sub

Private Sub txtLaudoTecnico_LostFocus()
        txtLaudoTecnico.BackColor = IniColorLostFocus
End Sub

Private Sub txtMaodeObra_GotFocus()
         With txtMaodeObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtMaodeObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtMaodeObra.Text = vbNullString Then txtMaodeObra.Text = "0,00"
            TxtDesconto.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtMaodeObra_LostFocus()
        If txtMaodeObra.Text <> vbNullString Then txtMaodeObra.Text = Format(txtMaodeObra.Text, cMaskCurrency)
        SCalculoTotalNaGrade
        txtMaodeObra.BackColor = IniColorLostFocus
End Sub

Private Sub txtObra_GotFocus()
        With txtObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtContrato.SetFocus
End Sub

Private Sub txtObra_LostFocus()
        txtObra.BackColor = IniColorLostFocus
End Sub

Private Sub TxtAosCuidados_GotFocus()
        With txtAosCuidados
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub TxtAosCuidados_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtFone.SetFocus
End Sub

Private Sub TxtAosCuidados_LostFocus()
        txtAosCuidados.BackColor = IniColorLostFocus
End Sub

Private Sub txtPatrimonio_GotFocus()
        With txtPatrimonio
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtPatrimonio_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actDataRetirada.SetFocus
End Sub

Private Sub txtPatrimonio_LostFocus()
        txtPatrimonio.BackColor = IniColorLostFocus
End Sub


