VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ManutencaoOSTerceiros 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Ordem de Serviço de Terceiros"
   ClientHeight    =   8490
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   17745
   Icon            =   "Manutencao_OSTerceiros.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8490
   ScaleWidth      =   17745
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameCadastroClientes 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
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
      Height          =   4695
      Left            =   2520
      TabIndex        =   150
      Top             =   8040
      Visible         =   0   'False
      Width           =   10575
      Begin VB.TextBox txtEstadoCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   2
         TabIndex        =   162
         ToolTipText     =   "Informe o Estado do Cliente"
         Top             =   2640
         Width           =   735
      End
      Begin VB.TextBox txtCidadeCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   5595
         MaxLength       =   50
         TabIndex        =   161
         ToolTipText     =   "Informe a Cidade do Cliente"
         Top             =   2640
         Width           =   2775
      End
      Begin VB.TextBox txtBairroCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   160
         ToolTipText     =   "Informe o Bairro do Cliente"
         Top             =   2640
         Width           =   2775
      End
      Begin VB.TextBox txtComplementoCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   159
         ToolTipText     =   "Informe o complemento do Cliente (ex. referência, segundo número, lote, quadra)."
         Top             =   2280
         Width           =   6615
      End
      Begin VB.TextBox txtNroCliente 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   10
         TabIndex        =   158
         ToolTipText     =   "Informe o número do endereço do Cliente"
         Top             =   1920
         Width           =   735
      End
      Begin VB.TextBox txtEnderecoCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   100
         TabIndex        =   157
         ToolTipText     =   "Informe o Endereço do Cliente"
         Top             =   1920
         Width           =   6615
      End
      Begin VB.TextBox txtNomeCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   1755
         MaxLength       =   80
         TabIndex        =   156
         Tag             =   "C"
         ToolTipText     =   "Informe o Nome do Cliente"
         Top             =   1200
         Width           =   6615
      End
      Begin VB.TextBox txtInscricaoEstadualCliente 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6480
         MaxLength       =   20
         TabIndex        =   155
         ToolTipText     =   "Informe RG/IE do Cliente"
         Top             =   840
         Width           =   1935
      End
      Begin VB.TextBox txtCnpjCliente 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   20
         TabIndex        =   154
         ToolTipText     =   "Informe CPF/CNPJ do Cliente"
         Top             =   840
         Width           =   2055
      End
      Begin VB.TextBox txtCelularCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   5595
         MaxLength       =   20
         TabIndex        =   153
         ToolTipText     =   "Informe Celular do Cliente"
         Top             =   3000
         Width           =   2775
      End
      Begin VB.TextBox txtTelefoneCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   20
         TabIndex        =   152
         ToolTipText     =   "Informe Telefone do Cliente"
         Top             =   3000
         Width           =   2775
      End
      Begin VB.CommandButton butCep 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   3000
         Picture         =   "Manutencao_OSTerceiros.frx":0C9A
         Style           =   1  'Graphical
         TabIndex        =   151
         Top             =   1560
         Width           =   375
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   18
         Left            =   8880
         TabIndex        =   163
         ToolTipText     =   "Sair "
         Top             =   3720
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
         Picture         =   "Manutencao_OSTerceiros.frx":2994
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   17
         Left            =   6720
         TabIndex        =   164
         ToolTipText     =   "Liberar Aumento de Crédito"
         Top             =   3720
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Confirma"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Manutencao_OSTerceiros.frx":2B86
         BackColor       =   14215660
      End
      Begin MSMask.MaskEdBox MaskCepCliente 
         Height          =   300
         Left            =   1755
         TabIndex        =   165
         ToolTipText     =   "Informe o número do CEP do Informe Telefone do Cliente"
         Top             =   1560
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "#####-###"
         PromptChar      =   "_"
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Estado:"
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
         Left            =   8565
         TabIndex        =   178
         Top             =   2640
         Width           =   765
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro:"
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
         Left            =   8910
         TabIndex        =   177
         Top             =   1920
         Width           =   420
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Complemento:"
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
         Left            =   240
         TabIndex        =   176
         Top             =   2280
         Width           =   1410
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cidade:"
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
         Index           =   13
         Left            =   4740
         TabIndex        =   175
         Top             =   2640
         Width           =   750
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cep:"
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
         Left            =   1185
         TabIndex        =   174
         Top             =   1560
         Width           =   465
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Bairro:"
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
         Left            =   1005
         TabIndex        =   173
         Top             =   2640
         Width           =   645
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Endereço:"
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
         Left            =   645
         TabIndex        =   172
         Top             =   1920
         Width           =   1005
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         Caption         =   "Cadastro Rápido de Clientes"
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
         Left            =   2880
         TabIndex        =   171
         Top             =   240
         Width           =   3975
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nome:"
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
         Left            =   960
         TabIndex        =   170
         Top             =   1200
         Width           =   630
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "RG/I.E:"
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
         Index           =   31
         Left            =   5640
         TabIndex        =   169
         Top             =   840
         Width           =   705
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "CPF/CNPJ:"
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
         Height          =   240
         Index           =   18
         Left            =   480
         TabIndex        =   168
         Top             =   840
         Width           =   1170
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Celular:"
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
         Left            =   4800
         TabIndex        =   167
         Top             =   3000
         Width           =   750
      End
      Begin VB.Label Label7 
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
         Left            =   720
         TabIndex        =   166
         Top             =   3000
         Width           =   945
      End
   End
   Begin VB.Frame FrameFaturar 
      Height          =   8415
      Left            =   0
      TabIndex        =   135
      Top             =   8280
      Visible         =   0   'False
      Width           =   17535
      Begin VB.TextBox txtCondicoesPagamento 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   6960
         MaxLength       =   20
         TabIndex        =   137
         ToolTipText     =   "Condições de Pagamento"
         Top             =   720
         Width           =   3135
      End
      Begin VB.TextBox txtObservacaoFatura 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   1020
         Left            =   6960
         MaxLength       =   255
         MultiLine       =   -1  'True
         TabIndex        =   136
         ToolTipText     =   "Observação da Fatura"
         Top             =   2640
         Width           =   9255
      End
      Begin SimpleCombo.Combo ComboSubGrupo 
         Height          =   315
         Left            =   6960
         TabIndex        =   138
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
         TabIndex        =   139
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
         TabIndex        =   140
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
         TabIndex        =   141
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
         Index           =   15
         Left            =   9840
         TabIndex        =   142
         ToolTipText     =   "Não Gerar Fatura"
         Top             =   5640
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
         Picture         =   "Manutencao_OSTerceiros.frx":2D65
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   16
         Left            =   6960
         TabIndex        =   143
         ToolTipText     =   "Gerar Fatura"
         Top             =   5640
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
         Picture         =   "Manutencao_OSTerceiros.frx":2F63
         BackColor       =   14215660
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
         TabIndex        =   149
         Top             =   240
         Width           =   3975
      End
      Begin VB.Image Image1 
         Height          =   3135
         Left            =   120
         Picture         =   "Manutencao_OSTerceiros.frx":3163
         Top             =   240
         Width           =   3600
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
         Index           =   35
         Left            =   4200
         TabIndex        =   148
         Top             =   720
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
         Left            =   4560
         TabIndex        =   147
         Top             =   1200
         Width           =   2220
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
         TabIndex        =   146
         Top             =   2160
         Width           =   1530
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
         TabIndex        =   145
         Top             =   1680
         Width           =   690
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
         Index           =   34
         Left            =   4800
         TabIndex        =   144
         Top             =   2640
         Width           =   1980
      End
   End
   Begin TabDlg.SSTab SSTabOrdemServico 
      Height          =   8175
      Left            =   240
      TabIndex        =   12
      Top             =   120
      Width           =   15615
      _ExtentX        =   27543
      _ExtentY        =   14420
      _Version        =   393216
      TabHeight       =   520
      BackColor       =   -2147483627
      TabCaption(0)   =   "Ordem Serviço"
      TabPicture(0)   =   "Manutencao_OSTerceiros.frx":516F
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "cmdConsultaClientes"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Peças /Serviços"
      TabPicture(1)   =   "Manutencao_OSTerceiros.frx":518B
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame7"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Frame8"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Financeiro"
      TabPicture(2)   =   "Manutencao_OSTerceiros.frx":51A7
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame9"
      Tab(2).ControlCount=   1
      Begin VB.CommandButton cmdConsultaClientes 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   7200
         Picture         =   "Manutencao_OSTerceiros.frx":51C3
         Style           =   1  'Graphical
         TabIndex        =   113
         Top             =   1800
         Width           =   375
      End
      Begin VB.Frame Frame9 
         Caption         =   "Fechamento Financeiro"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   7695
         Left            =   -74880
         TabIndex        =   79
         Top             =   360
         Width           =   15375
         Begin VB.Frame Frame4 
            ForeColor       =   &H00808080&
            Height          =   1695
            Left            =   10320
            TabIndex        =   128
            Top             =   480
            Width           =   3615
            Begin VB.TextBox txtDataFatura 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               DataField       =   "Cnpj"
               DataSource      =   "datCliente"
               Height          =   300
               Left            =   2040
               Locked          =   -1  'True
               MaxLength       =   20
               TabIndex        =   130
               ToolTipText     =   "Data da Fatura"
               Top             =   360
               Width           =   1095
            End
            Begin VB.TextBox txtFatura 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               DataField       =   "Cnpj"
               DataSource      =   "datCliente"
               Height          =   300
               Left            =   480
               Locked          =   -1  'True
               MaxLength       =   20
               TabIndex        =   129
               ToolTipText     =   "Numero da Fatura"
               Top             =   360
               Width           =   975
            End
            Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
               Height          =   735
               Index           =   19
               Left            =   480
               TabIndex        =   179
               ToolTipText     =   "Reimprimir Fatura"
               Top             =   840
               Width           =   2535
               _ExtentX        =   4471
               _ExtentY        =   1296
               Caption         =   "Reimprimir Fatura"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Picture         =   "Manutencao_OSTerceiros.frx":6EBD
               BackColor       =   14215660
            End
            Begin VB.Label LabelOrcamento 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Fatura:"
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
               Index           =   36
               Left            =   480
               TabIndex        =   180
               Top             =   120
               Width           =   615
            End
            Begin VB.Label LabelOrcamento 
               AutoSize        =   -1  'True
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
               ForeColor       =   &H00404040&
               Height          =   240
               Index           =   13
               Left            =   2040
               TabIndex        =   131
               Top             =   120
               Width           =   480
            End
         End
         Begin VB.TextBox txtMotivoDesconto 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1920
            TabIndex        =   111
            ToolTipText     =   "Motivo do Desconto"
            Top             =   3600
            Width           =   4695
         End
         Begin VB.TextBox txtMotivoAcrescimo 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1920
            TabIndex        =   109
            ToolTipText     =   "Motivo do Acréscimo"
            Top             =   2880
            Width           =   4695
         End
         Begin VB.TextBox txtNotaFiscalServico 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1920
            MaxLength       =   150
            TabIndex        =   106
            ToolTipText     =   "Nota Fiscal de Serviço"
            Top             =   5280
            Width           =   1455
         End
         Begin VB.TextBox txtNotaFiscalVenda 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   240
            MaxLength       =   150
            TabIndex        =   105
            ToolTipText     =   "Nota Fiscal de Venda"
            Top             =   5280
            Width           =   1455
         End
         Begin VB.TextBox txtTotalOS 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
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
            Height          =   540
            Left            =   240
            Locked          =   -1  'True
            MaxLength       =   150
            TabIndex        =   103
            ToolTipText     =   "Total Geral da Ordem de Serviço"
            Top             =   4320
            Width           =   3135
         End
         Begin VB.TextBox txtValorDesconto 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   240
            MaxLength       =   150
            TabIndex        =   101
            ToolTipText     =   "Valor de Desconto"
            Top             =   3600
            Width           =   1455
         End
         Begin VB.TextBox txtValorAcrescimo 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   240
            MaxLength       =   150
            TabIndex        =   99
            ToolTipText     =   "Valor de Acrescimo"
            Top             =   2880
            Width           =   1455
         End
         Begin VB.TextBox txtTotalPecas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   300
            Left            =   1920
            Locked          =   -1  'True
            MaxLength       =   150
            TabIndex        =   96
            ToolTipText     =   "Total de Peças"
            Top             =   2160
            Width           =   1455
         End
         Begin VB.TextBox txtTotalServicos 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   300
            Left            =   240
            Locked          =   -1  'True
            MaxLength       =   150
            TabIndex        =   95
            ToolTipText     =   "Total de Serviço"
            Top             =   2160
            Width           =   1455
         End
         Begin VB.TextBox txtFuncionarioBaixouOS 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   240
            TabIndex        =   93
            Top             =   1320
            Width           =   4695
         End
         Begin SimpleCombo.Combo cboFormaPagamento 
            Height          =   315
            Left            =   240
            TabIndex        =   91
            Top             =   600
            Width           =   4695
            _ExtentX        =   8281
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
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Motivo do Desconto"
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
            Index           =   30
            Left            =   1920
            TabIndex        =   112
            Top             =   3360
            Width           =   1980
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Motivo do Acréscimo"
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
            Index           =   29
            Left            =   1920
            TabIndex        =   110
            Top             =   2640
            Width           =   2055
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "NS-e (Serviço)"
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
            Index           =   28
            Left            =   1920
            TabIndex        =   108
            Top             =   5040
            Width           =   1485
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "NF-e (Venda)"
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
            Left            =   240
            TabIndex        =   107
            Top             =   5040
            Width           =   1350
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Total da O.S."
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
            Index           =   26
            Left            =   240
            TabIndex        =   104
            Top             =   4080
            Width           =   1335
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Vl. Desconto"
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
            Left            =   240
            TabIndex        =   102
            Top             =   3360
            Width           =   1260
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Vl. Acrescimo"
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
            Index           =   24
            Left            =   240
            TabIndex        =   100
            Top             =   2640
            Width           =   1335
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Total Peças"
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
            Left            =   1920
            TabIndex        =   98
            Top             =   1920
            Width           =   1170
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Total Serviço"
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
            Index           =   22
            Left            =   240
            TabIndex        =   97
            Top             =   1920
            Width           =   1320
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Funcionario Que Baixou"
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
            Left            =   240
            TabIndex        =   94
            Top             =   1080
            Width           =   2295
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            Caption         =   "Forma de Pagamento:"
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
            Left            =   240
            TabIndex        =   92
            Top             =   360
            Width           =   2175
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Serviços a Executar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   3855
         Left            =   -74880
         TabIndex        =   66
         Top             =   360
         Width           =   15255
         Begin VB.TextBox txtLinhaGridServico 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   240
            MaxLength       =   150
            TabIndex        =   184
            Top             =   1680
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.TextBox txtCodigoServico 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   120
            MaxLength       =   150
            TabIndex        =   119
            ToolTipText     =   "Codigo do Serviço"
            Top             =   480
            Width           =   1455
         End
         Begin VB.CommandButton cmdServico 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   1560
            Picture         =   "Manutencao_OSTerceiros.frx":70A6
            Style           =   1  'Graphical
            TabIndex        =   78
            Top             =   480
            Width           =   375
         End
         Begin VB.TextBox txtValorTotalServico 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   11400
            MaxLength       =   150
            TabIndex        =   73
            ToolTipText     =   "Total"
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox txtValorUnitarioServico 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   9840
            MaxLength       =   150
            TabIndex        =   71
            ToolTipText     =   "Unitario"
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox txtQuantidadeServico 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   8520
            MaxLength       =   150
            TabIndex        =   69
            ToolTipText     =   "Quantidade"
            Top             =   480
            Width           =   1215
         End
         Begin VB.TextBox txtServico 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   2160
            TabIndex        =   68
            ToolTipText     =   "Descrição do Serviço"
            Top             =   480
            Width           =   6255
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridServicos 
            Height          =   2775
            Left            =   120
            TabIndex        =   67
            Top             =   960
            Width           =   15015
            _ExtentX        =   26485
            _ExtentY        =   4895
            _Version        =   393216
            FixedCols       =   0
            FocusRect       =   2
            ScrollBars      =   2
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   10
            Left            =   13320
            TabIndex        =   75
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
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
            Picture         =   "Manutencao_OSTerceiros.frx":8DA0
            BackColor       =   14215660
            ForeColor       =   4210752
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   11
            Left            =   14280
            TabIndex        =   76
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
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
            Picture         =   "Manutencao_OSTerceiros.frx":927A
            BackColor       =   14215660
            ForeColor       =   4210752
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Codigo"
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
            Index           =   31
            Left            =   120
            TabIndex        =   120
            Top             =   240
            Width           =   660
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Serviço"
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
            Left            =   2160
            TabIndex        =   77
            Top             =   240
            Width           =   735
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Total"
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
            Left            =   11400
            TabIndex        =   74
            Top             =   240
            Width           =   1080
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Unitario"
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
            Left            =   9840
            TabIndex        =   72
            Top             =   240
            Width           =   1320
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Qtde."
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
            Left            =   8520
            TabIndex        =   70
            Top             =   240
            Width           =   555
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Peças"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   3735
         Left            =   -74880
         TabIndex        =   64
         Top             =   4320
         Width           =   15255
         Begin VB.TextBox txtLinhaGridPeca 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   240
            MaxLength       =   150
            TabIndex        =   183
            Top             =   1560
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.TextBox txtEstoqueAtual 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   8520
            Locked          =   -1  'True
            MaxLength       =   150
            TabIndex        =   123
            ToolTipText     =   "Estoque Atual"
            Top             =   480
            Width           =   855
         End
         Begin VB.TextBox txtCodigoPeca 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   120
            MaxLength       =   150
            TabIndex        =   121
            ToolTipText     =   "Codigo da Peça"
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox txtValorTotalPeca 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   11880
            MaxLength       =   150
            TabIndex        =   87
            ToolTipText     =   "Total"
            Top             =   480
            Width           =   1335
         End
         Begin VB.TextBox txtValorUnitarioPeca 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   10440
            MaxLength       =   150
            TabIndex        =   85
            ToolTipText     =   "Unitario"
            Top             =   480
            Width           =   1335
         End
         Begin VB.TextBox txtQuantidadePeca 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   9480
            MaxLength       =   150
            TabIndex        =   83
            ToolTipText     =   "Quantidade"
            Top             =   480
            Width           =   855
         End
         Begin VB.CommandButton cmdPecas 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   1560
            Picture         =   "Manutencao_OSTerceiros.frx":9721
            Style           =   1  'Graphical
            TabIndex        =   82
            Top             =   480
            Width           =   375
         End
         Begin VB.TextBox txtPeca 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   2040
            TabIndex        =   80
            ToolTipText     =   "Descrição"
            Top             =   480
            Width           =   6375
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPecas 
            Height          =   2655
            Left            =   120
            TabIndex        =   65
            Top             =   960
            Width           =   15015
            _ExtentX        =   26485
            _ExtentY        =   4683
            _Version        =   393216
            FixedCols       =   0
            FocusRect       =   2
            ScrollBars      =   2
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   12
            Left            =   13440
            TabIndex        =   89
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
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
            Picture         =   "Manutencao_OSTerceiros.frx":B41B
            BackColor       =   14215660
            ForeColor       =   4210752
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   13
            Left            =   14280
            TabIndex        =   90
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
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
            Picture         =   "Manutencao_OSTerceiros.frx":B8F5
            BackColor       =   14215660
            ForeColor       =   4210752
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Estoque"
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
            Left            =   8520
            TabIndex        =   124
            Top             =   240
            Width           =   795
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Codigo"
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
            Index           =   32
            Left            =   120
            TabIndex        =   122
            Top             =   240
            Width           =   660
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Total"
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
            Left            =   11880
            TabIndex        =   88
            Top             =   240
            Width           =   1080
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Unitario"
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
            Left            =   10440
            TabIndex        =   86
            Top             =   240
            Width           =   1320
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Qtde."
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
            Left            =   9480
            TabIndex        =   84
            Top             =   240
            Width           =   555
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Peça"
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
            Left            =   2040
            TabIndex        =   81
            Top             =   240
            Width           =   600
         End
      End
      Begin VB.Frame Frame1 
         Height          =   7695
         Left            =   120
         TabIndex        =   13
         Top             =   360
         Width           =   15375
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
            Height          =   300
            Left            =   12960
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   133
            ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
            Top             =   1440
            Width           =   2055
         End
         Begin VB.Frame FrameFatura 
            Caption         =   "STATUS"
            ForeColor       =   &H00808080&
            Height          =   855
            Left            =   12840
            TabIndex        =   126
            Top             =   240
            Width           =   2295
            Begin VB.TextBox txtStatus 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               DataSource      =   "datCliente"
               Height          =   300
               Left            =   120
               Locked          =   -1  'True
               MaxLength       =   20
               TabIndex        =   127
               ToolTipText     =   "Status da O.S."
               Top             =   360
               Width           =   2055
            End
         End
         Begin VB.TextBox vrtAutomatico 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   1920
            MaxLength       =   6
            TabIndex        =   125
            Top             =   120
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.TextBox txtIDCliente 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1080
            MaxLength       =   150
            TabIndex        =   118
            Top             =   1080
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.CommandButton CommandButtonCadaster 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   2
            Left            =   7440
            Picture         =   "Manutencao_OSTerceiros.frx":BD9C
            Style           =   1  'Graphical
            TabIndex        =   117
            ToolTipText     =   "Cadastro Rápido de Clientes"
            Top             =   1440
            Width           =   375
         End
         Begin VB.CommandButton cmdConsultaEquipamento 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   13080
            Picture         =   "Manutencao_OSTerceiros.frx":E16E
            Style           =   1  'Graphical
            TabIndex        =   114
            Top             =   3600
            Width           =   375
         End
         Begin VB.TextBox txtIDOrdemServico 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   420
            Left            =   240
            MaxLength       =   6
            TabIndex        =   40
            Top             =   480
            Width           =   1575
         End
         Begin VB.Frame Frame2 
            Caption         =   "Encerrada"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   615
            Left            =   8040
            TabIndex        =   37
            Top             =   360
            Visible         =   0   'False
            Width           =   1935
            Begin VB.OptionButton OptEncerrada 
               Caption         =   "Sim"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Index           =   0
               Left            =   120
               TabIndex        =   39
               Top             =   240
               Width           =   735
            End
            Begin VB.OptionButton OptEncerrada 
               Caption         =   "Não"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   1
               Left            =   960
               TabIndex        =   38
               Top             =   240
               Value           =   -1  'True
               Width           =   735
            End
         End
         Begin VB.TextBox txtObservacao 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   900
            Left            =   240
            MultiLine       =   -1  'True
            TabIndex        =   36
            ToolTipText     =   "Observação"
            Top             =   5280
            Width           =   12855
         End
         Begin VB.TextBox txtEquipamento 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   240
            MaxLength       =   150
            TabIndex        =   35
            ToolTipText     =   "Descrição do Equipamento"
            Top             =   3600
            Width           =   12855
         End
         Begin VB.TextBox txtMedidor 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   2880
            MaxLength       =   150
            TabIndex        =   34
            ToolTipText     =   "Observação"
            Top             =   2880
            Width           =   1455
         End
         Begin VB.TextBox txtNotaFiscalGarantia 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   4560
            MaxLength       =   150
            TabIndex        =   33
            ToolTipText     =   "Observação"
            Top             =   2880
            Width           =   1455
         End
         Begin VB.TextBox txtCliente 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   240
            Locked          =   -1  'True
            TabIndex        =   32
            ToolTipText     =   "Cliente "
            Top             =   1440
            Width           =   6855
         End
         Begin VB.TextBox txtContato 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   240
            TabIndex        =   31
            ToolTipText     =   "Contato ou Responsavel"
            Top             =   2160
            Width           =   7215
         End
         Begin VB.TextBox txtEmail 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   8040
            TabIndex        =   30
            ToolTipText     =   "E-mail"
            Top             =   2160
            Width           =   4695
         End
         Begin VB.TextBox txtDefeitoApresentado 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   660
            Left            =   240
            MaxLength       =   150
            TabIndex        =   29
            ToolTipText     =   "Descrição do Defeito"
            Top             =   4320
            Width           =   12855
         End
         Begin VB.Frame Frame5 
            Caption         =   "Dados de Cancelamento"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1335
            Left            =   240
            TabIndex        =   17
            Top             =   6240
            Width           =   12975
            Begin VB.Frame Frame6 
               Caption         =   "O.S. Cancelada"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   735
               Left            =   360
               TabIndex        =   20
               Top             =   360
               Width           =   2055
               Begin VB.OptionButton OptCancelada 
                  Caption         =   "Sim"
                  BeginProperty Font 
                     Name            =   "Verdana"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   255
                  Index           =   0
                  Left            =   240
                  TabIndex        =   22
                  Top             =   360
                  Width           =   735
               End
               Begin VB.OptionButton OptCancelada 
                  Caption         =   "Não"
                  BeginProperty Font 
                     Name            =   "Verdana"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   195
                  Index           =   1
                  Left            =   1080
                  TabIndex        =   21
                  Top             =   360
                  Value           =   -1  'True
                  Width           =   735
               End
            End
            Begin VB.TextBox txtMotivoCancelamento 
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               DataField       =   "Cnpj"
               DataSource      =   "datCliente"
               Height          =   300
               Left            =   5280
               MaxLength       =   150
               TabIndex        =   19
               ToolTipText     =   "Motivo do Cancelamento"
               Top             =   720
               Width           =   3615
            End
            Begin VB.TextBox txtResponsavelCancelamento 
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               DataField       =   "Cnpj"
               DataSource      =   "datCliente"
               Height          =   300
               Left            =   9120
               MaxLength       =   150
               TabIndex        =   18
               ToolTipText     =   "Responsavel do Cancelamento"
               Top             =   720
               Width           =   3615
            End
            Begin rdActiveDate.ActiveDate actDataCancelamento 
               Height          =   315
               Left            =   2760
               TabIndex        =   23
               Top             =   720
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
            Begin MSMask.MaskEdBox makHorarioCancelamento 
               Height          =   300
               Left            =   4440
               TabIndex        =   24
               Tag             =   "C"
               ToolTipText     =   "Informe a Hora Inicial do serviço executado"
               Top             =   720
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               MaxLength       =   5
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Mask            =   "99:99"
               PromptChar      =   "_"
            End
            Begin VB.Label LabelFinancas 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               Caption         =   "Data Cancel."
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
               Left            =   2850
               TabIndex        =   28
               Top             =   480
               Width           =   1275
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Horário"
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
               Left            =   4440
               TabIndex        =   27
               Top             =   480
               Width           =   690
            End
            Begin VB.Label LabelOrcamento 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Motivo"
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
               Left            =   5280
               TabIndex        =   26
               Top             =   480
               Width           =   660
            End
            Begin VB.Label LabelOrcamento 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Responsável"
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
               Left            =   9120
               TabIndex        =   25
               Top             =   480
               Width           =   1215
            End
         End
         Begin VB.Frame Frame3 
            Caption         =   "Em Garantia"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   615
            Left            =   9840
            TabIndex        =   14
            Top             =   360
            Width           =   1935
            Begin VB.OptionButton OptGarantia 
               Caption         =   "Sim"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Index           =   0
               Left            =   120
               TabIndex        =   16
               Top             =   240
               Width           =   735
            End
            Begin VB.OptionButton OptGarantia 
               Caption         =   "Não"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   1
               Left            =   960
               TabIndex        =   15
               Top             =   240
               Value           =   -1  'True
               Width           =   735
            End
         End
         Begin rdActiveDate.ActiveDate actDataEmissao 
            Height          =   315
            Left            =   2385
            TabIndex        =   41
            Top             =   600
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
         Begin rdActiveDate.ActiveDate actDataAprovacao 
            Height          =   315
            Left            =   4200
            TabIndex        =   42
            Top             =   600
            Width           =   1665
            _ExtentX        =   2937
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
         Begin rdActiveDate.ActiveDate actDataPrevisao 
            Height          =   315
            Left            =   6120
            TabIndex        =   43
            Top             =   600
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
         Begin rdActiveDate.ActiveDate actDataEntrada 
            Height          =   315
            Left            =   240
            TabIndex        =   44
            Top             =   2880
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
         Begin MSMask.MaskEdBox MaskHorarioEntrada 
            Height          =   300
            Left            =   1920
            TabIndex        =   45
            Tag             =   "C"
            ToolTipText     =   "Informe a Hora Inicial do serviço executado"
            Top             =   2880
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   529
            _Version        =   393216
            MaxLength       =   5
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Mask            =   "99:99"
            PromptChar      =   "_"
         End
         Begin rdActiveDate.ActiveDate actDataNotaGarantia 
            Height          =   315
            Left            =   6120
            TabIndex        =   46
            Top             =   2880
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
         Begin SimpleCombo.Combo cboRepresentante 
            Height          =   315
            Left            =   8040
            TabIndex        =   47
            Top             =   1440
            Width           =   4695
            _ExtentX        =   8281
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
         Begin SimpleCombo.Combo cboMecanico 
            Height          =   315
            Left            =   8040
            TabIndex        =   115
            Top             =   2880
            Width           =   4695
            _ExtentX        =   8281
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
            ForeColor       =   &H00808080&
            Height          =   240
            Index           =   33
            Left            =   13440
            TabIndex        =   134
            Top             =   1200
            Width           =   1185
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            Caption         =   "Mecânico"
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
            Left            =   8040
            TabIndex        =   116
            Top             =   2640
            Width           =   930
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Ordem Serviço"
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
            Index           =   10
            Left            =   240
            TabIndex        =   63
            Top             =   240
            Width           =   1440
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Data Emissão"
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
            Left            =   2430
            TabIndex        =   62
            Top             =   360
            Width           =   1320
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Previsão entrega"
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
            Left            =   6135
            TabIndex        =   61
            Top             =   360
            Width           =   1665
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Data Aprovação"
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
            Left            =   4170
            TabIndex        =   60
            Top             =   360
            Width           =   1590
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Observação"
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
            Left            =   240
            TabIndex        =   59
            Top             =   5040
            Width           =   1170
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Equipamento"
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
            Left            =   240
            TabIndex        =   58
            Top             =   3360
            Width           =   1260
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Data Entrada"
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
            Left            =   300
            TabIndex        =   57
            Top             =   2640
            Width           =   1305
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Horário"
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
            Left            =   1920
            TabIndex        =   56
            Top             =   2640
            Width           =   690
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Medidor"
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
            Left            =   2880
            TabIndex        =   55
            Top             =   2640
            Width           =   765
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Nota Fiscal"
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
            Left            =   4560
            TabIndex        =   54
            Top             =   2640
            Width           =   1095
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data Nota "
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
            Left            =   6120
            TabIndex        =   53
            Top             =   2640
            Width           =   1080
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
            Index           =   6
            Left            =   240
            TabIndex        =   52
            Top             =   1200
            Width           =   765
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            Caption         =   "Representante:"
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
            Index           =   107
            Left            =   8040
            TabIndex        =   51
            Top             =   1200
            Width           =   1530
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contato/Responsável"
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
            Left            =   240
            TabIndex        =   50
            Top             =   1920
            Width           =   2100
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "E-mail"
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
            Left            =   8040
            TabIndex        =   49
            Top             =   1920
            Width           =   600
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Defeito Apresentado"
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
            Index           =   10
            Left            =   240
            TabIndex        =   48
            Top             =   4080
            Width           =   2025
         End
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7575
      Left            =   16080
      ScaleHeight     =   7575
      ScaleWidth      =   1575
      TabIndex        =   0
      Top             =   240
      Width           =   1575
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   870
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
         Picture         =   "Manutencao_OSTerceiros.frx":FE68
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   870
         TabIndex        =   2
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
         Picture         =   "Manutencao_OSTerceiros.frx":10040
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   3
         ToolTipText     =   "Imprimir Ordem de Serviço"
         Top             =   1200
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "Manutencao_OSTerceiros.frx":10249
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   4
         ToolTipText     =   "Pesquisa"
         Top             =   1920
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "Manutencao_OSTerceiros.frx":10446
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Exclusão da Ordem de Serviço"
         Top             =   2640
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "Manutencao_OSTerceiros.frx":1064F
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Gravar ou Alterar Ordem de Serviço"
         Top             =   3360
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "Manutencao_OSTerceiros.frx":10836
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   7
         ToolTipText     =   "Incluir uma nova Ordem de Serviço"
         Top             =   4080
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "Manutencao_OSTerceiros.frx":109C1
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   8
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
         Picture         =   "Manutencao_OSTerceiros.frx":10B5B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   9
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
         Picture         =   "Manutencao_OSTerceiros.frx":10D67
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   10
         ToolTipText     =   "Sair da Ordem de Serviço"
         Top             =   6960
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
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
         Picture         =   "Manutencao_OSTerceiros.frx":10F41
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   14
         Left            =   0
         TabIndex        =   132
         ToolTipText     =   "Gerar Fatura "
         Top             =   4800
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Faturar   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Manutencao_OSTerceiros.frx":11135
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   20
         Left            =   0
         TabIndex        =   181
         ToolTipText     =   "Gerar NFe"
         Top             =   6240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "NFe       "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Manutencao_OSTerceiros.frx":1131E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   21
         Left            =   0
         TabIndex        =   182
         ToolTipText     =   "Encerrar a Ordem de Serviço"
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Encerrar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Manutencao_OSTerceiros.frx":11527
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   15960
      TabIndex        =   11
      Top             =   7920
      Width           =   1695
      _ExtentX        =   2990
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
      Picture         =   "Manutencao_OSTerceiros.frx":1171A
      BackColor       =   16761024
      ForeColor       =   16764879
   End
End
Attribute VB_Name = "ManutencaoOSTerceiros"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstOrdemServico As New ADODB.Recordset
Dim rstOrdemServicoItens As New ADODB.Recordset
Dim rstServicos As New ADODB.Recordset
Dim cmdServicos  As New ADODB.Command
Dim rstPeças As New ADODB.Recordset
Dim cmdPeças As New ADODB.Command
Dim cmdOrdemServico As New ADODB.Command
Dim sqlOrdemServico As String
Dim CountFor As Integer
Dim TotalEquipamentos As Integer
Dim IDManutencao, IDServico, IDPeca As Long
Dim aDiaFatura() As Integer
Dim axUltimaFatura As String

 
Private Sub SCondicaoDePagamento()
          Dim NovoValor As Currency
          Dim CountVezes As Integer
          Dim ADataE As Date
          If Len(Trim(txtCondicoesPagamento.Text)) = 0 Then txtCondicoesPagamento.Text = 0
          SGradeCondicoesPagamento
          With MSHFlexGridPagamento
               .Row = 1
               If InStr(1, UCase(txtCondicoesPagamento.Text), "VISTA") > 0 Then
                  .TextMatrix(.Row, 0) = Format(txtTotalOS.Text, cMaskCurrency)
                  .TextMatrix(.Row, 1) = Format(Date, cMaskDateFour)
                  .TextMatrix(.Row, 2) = F_Week(Format(Date, cMaskDateFour), IniToShowExtenseDate)
               Else
                  'Trazer os dias e quantidade
                  SDiasParaFaturar txtCondicoesPagamento.Text & "/"
                  Let NovoValor = Round(CDbl(txtTotalOS.Text) / UBound(aDiaFatura), 2)
                  For CountVezes = 1 To UBound(aDiaFatura)
                      If CountVezes = 1 Then
                         If (NovoValor * UBound(aDiaFatura)) <> CDbl(txtTotalOS.Text) Then
                            .TextMatrix(CountVezes, 0) = Format(NovoValor + CDbl(txtTotalOS.Text) - (NovoValor * UBound(aDiaFatura)), cMaskCurrency)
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

Private Sub SCalculoOrdemServico()
          On Error Resume Next
          
          Dim pContadorLoop As Currency
          Dim xQuantidade As Integer
          Dim xValor As Currency
          
          If txtValorDesconto.Text = "" Then txtValorDesconto.Text = 0
          txtTotalServicos.Text = "0,00"
          txtTotalPecas.Text = "0,00"
          With MSHFlexGridServicos
                For pContadorLoop = 1 To .Rows - 1
                    If .TextMatrix(pContadorLoop, 5) <> vbNullString Then
                         txtTotalServicos.Text = txtTotalServicos.Text + CDbl(.TextMatrix(pContadorLoop, 5))
                     End If
                Next
          End With

          With MSHFlexGridPecas
                For pContadorLoop = 1 To .Rows - 1
                     If .TextMatrix(pContadorLoop, 1) <> vbNullString Then
                         txtTotalPecas.Text = txtTotalPecas.Text + CDbl(.TextMatrix(pContadorLoop, 6))
                     End If
                Next
           End With
           txtTotalServicos.Text = Format(txtTotalServicos.Text, cMaskCurrency)
           txtTotalPecas.Text = Format(txtTotalPecas.Text, cMaskCurrency)
           txtTotalOS.Text = Format(CDbl(txtTotalServicos.Text) + CDbl(txtTotalPecas.Text) + CDbl(txtValorAcrescimo.Text) - CDbl(txtValorDesconto.Text), cMaskCurrency)
           S_EndOFMessage

End Sub
Private Sub StoInsertServico()
        If txtCodigoServico.Text = "" Or txtServico.Text = "" Or txtQuantidadeServico.Text = "" Or txtValorUnitarioServico.Text = "" Or txtValorTotalServico.Text = "" Then
              Exit Sub
        End If
        'If txtLinhaGridServico.Text <> "" Then MSHFlexGridServicos.RemoveItem txtLinhaGridServico.Text
        txtLinhaGridServico.Text = ""
        With MSHFlexGridServicos
                .Row = .Rows - 1
                .Col = 0: .Text = IDServico
                .Col = 1: .Text = txtCodigoServico.Text
                .Col = 2: .Text = txtServico.Text
                .Col = 3: .Text = IIf(IsNull(txtQuantidadeServico.Text), 0, txtQuantidadeServico.Text)
                .Col = 4: .Text = IIf(IsNull(txtValorUnitarioServico.Text), 0, Format(txtValorUnitarioServico.Text, cMaskCurrency))
                .Col = 5: .Text = IIf(IsNull(txtValorTotalServico.Text), 0, Format(txtValorTotalServico.Text, cMaskCurrency))
                .AddItem vbNullString
                .Row = .Rows - 1
        End With
        SToNewServico
End Sub
Private Sub StoInsertPeca()
         If txtCodigoPeca.Text = "" Or txtPeca.Text = "" Or txtQuantidadePeca.Text = "" Or txtValorUnitarioPeca.Text = "" Or txtValorTotalPeca.Text = "" Then
              Exit Sub
         End If
         With MSHFlexGridPecas
                .Row = .Rows - 1
                .Col = 0: .Text = IDPeca
                .Col = 1: .Text = txtCodigoPeca.Text
                .Col = 2: .Text = txtPeca.Text
                .Col = 3: .Text = IIf(IsNull(txtEstoqueAtual.Text), 0, txtEstoqueAtual.Text)
                .Col = 4: .Text = IIf(IsNull(txtQuantidadePeca.Text), 0, txtQuantidadePeca.Text)
                .Col = 5: .Text = IIf(IsNull(txtValorUnitarioPeca.Text), 0, Format(txtValorUnitarioPeca.Text, cMaskCurrency))
                .Col = 6: .Text = IIf(IsNull(txtValorTotalPeca.Text), 0, Format(txtValorTotalPeca.Text, cMaskCurrency))
                .AddItem vbNullString
                .Row = .Rows - 1
        End With
        SToNewPeca
End Sub

Private Sub SCombos()
        Dim rstCombos As New ADODB.Recordset
        Dim cmdCombos As New ADODB.Command
        
        Set cmdCombos.ActiveConnection = CnnConexao
            cmdCombos.CommandText = "Pesquisa_Representante"
        Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
        With rstCombos
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                cboRepresentante.DataArray = .GetRows(.RecordCount)
             End If
             .Close
             Set rstCombos = Nothing
             Set cmdCombos = Nothing
        End With
        
        Set cmdCombos.ActiveConnection = CnnConexao
            cmdCombos.CommandText = "Pesquisa_Mecanicos"
        Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
        With rstCombos
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                cboMecanico.DataArray = .GetRows(.RecordCount)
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
                  Dim rstSubGrupo As New ADODB.Recordset
                  Dim cmdSubGrupo As New ADODB.Command
                  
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
               Set rstCombos = cmdCombos.Execute(, Array(EmpresaID), adCmdStoredProc)
               With rstCombos
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComboBanco.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstCombos = Nothing
                    Set cmdCombos = Nothing
                 End With
                 
                
                Set cmdCombos.ActiveConnection = CnnConexao
                    cmdCombos.CommandText = "Pesquisa_FormaPagamentoFinanceiro"
                Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
                With rstCombos
                     If .RecordCount > 0 Then
                        .MoveLast: .MoveFirst
                        cboFormaPagamento.DataArray = .GetRows(.RecordCount)
                     End If
                     .Close
                     Set rstCombos = Nothing
                     Set cmdCombos = Nothing
                End With
                 
        S_EndOFMessage

End Sub
Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
                .PassVarWhoForm = Me.Name
                .PassVarWhoField = "OrdemServiço"
                .Show
        End With
        S_EndOFMessage
End Sub
Private Function FOrdemServico(argString As String) As Boolean
          Dim Flag As Boolean

          Let Flag = True

          Select Case argString
                 Case "Cnpj"
                    If Trim(txtCnpjCliente.Text) = vbNullString Then
                       S_ErroBox "O Campo CNPJ não pode ficar Vazio.", _
                                "Este é um campo chave, ou seja, um campo de busca e diferenciação entre registro, por isso é importante o seu preenchimento.", _
                                "Validação de Campo..."
                       Flag = False
                    End If
                    If IniValidationCnpj Then
                       If Len(F_OnlyNumbers(txtCnpjCliente.Text)) = 11 Then
                          If Not Is_CPF(F_OnlyNumbers(txtCnpjCliente.Text)) Then
                             S_ErroBox "O CPF é invalido", _
                                           "Pela conferencia dos numeros que compoem o CPF, não há validação dos digitos.  Verifique erros de digitação", _
                                           "Validação de Campos - CPF..."
                             Flag = False
                          Else
                              If Len(txtCnpjCliente.Text) = 11 Then txtCnpjCliente.Text = Left(txtCnpjCliente.Text, 3) + "." + Mid(txtCnpjCliente.Text, 4, 3) + "." + Mid(txtCnpjCliente.Text, 7, 3) + "-" + Right(txtCnpjCliente.Text, 2)
                          End If
                       Else
                           If Not Is_CNPJ(F_OnlyNumbers(txtCnpjCliente.Text)) Then
                              S_ErroBox "O CNPJ é invalido", _
                                            "Pela conferencia dos numeros que compõem o CNPJ, não há validação dos digitos.  Verifique erros de digitação.", _
                                            "Validação de Campos"
                              Flag = False
                           Else
                               If Len(txtCnpjCliente.Text) = 14 Then txtCnpjCliente.Text = Left(txtCnpjCliente.Text, 2) + "." + Mid(txtCnpjCliente.Text, 3, 3) + "." + Mid(txtCnpjCliente.Text, 6, 3) + "/" + Mid(txtCnpjCliente.Text, 9, 4) + "-" + Right(txtCnpjCliente.Text, 2)
                           End If
                        End If
                      End If
               
                 Case "DataEmissao"
                     If actDataEmissao.Text = "" Then
                         S_ErroBox "O Data da Ordem de Serviço não foi informada.", _
                                   "É necessário informar a Data para a manutenção.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                 Case "Cliente"
                      If txtCliente.Text = "" Then
                         S_ErroBox "O Cliente não foi informado.", _
                                   "É necessário informar um cliente para a manutenção.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
               
                 Case "Equipamento"
                     If txtEquipamento.Text = vbNullString Then
                         S_ErroBox "O Equipamento não foi informado.", _
                                   "É necessário informar um Equipamento para a manutenção.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                 Case "Defeito"
                      If txtDefeitoApresentado.Text = vbNullString Then
                        S_ErroBox "O defeito não foi informado...", _
                                  "É necessário informar o defeito para a manutenção.", _
                                  "Validação de Campos"
                        Let Flag = False
                      End If
          End Select
          Select Case argString
                    Case "Data": actDataEmissao.SetFocus
                    Case "Cliente": txtCliente.SetFocus
                    Case "Defeito": txtDefeitoApresentado.SetFocus
          End Select

          FOrdemServico = Flag
          S_EndOFMessage
End Function

Private Sub SToSave(Arg As Boolean)

        On Error GoTo errGoSToSave
       
        Dim DataExpirar As Date

        If OptCancelada(0).Value Or txtStatus.Text = "CANCELADA" Then
                MsgBox "Esta Ordem de Serviço foi Encerrada ou Cancelada." & vbCrLf & vbCrLf & "Não pode ser mais alterado.", vbCritical, "Verificação de Dados"
                Exit Sub
        End If
        If txtStatus.Text = "FATURADA" Then
                MsgBox "Esta Ordem de Serviço já foi Faturada. " & vbCrLf & vbCrLf & "Não pode ser mais alterado.", vbCritical, "Verificação de Dados"
                Exit Sub
        End If

        Dim CountDetalhes As Integer
        Dim InclusaoOrcamento As Boolean

        S_Message "Consistencia dos dados..."
                 If Not FOrdemServico("Cliente") Then GoTo GoSToSave
                 If Not FOrdemServico("DataEmissao") Then GoTo GoSToSave
                 If Not FOrdemServico("VencimentoLocacao") Then GoTo GoSToSave
                 If Not FOrdemServico("Estoque") Then GoTo GoSToSave
                 If Not FOrdemServico("NF") Then GoTo GoSToSave
                 SCalculoOrdemServico

                 DataExpirar = DateAdd("d", 5, DataDemo)

                 If Format(DataExpirar, "yyyy/mm/dd") < Format(actDataEmissao.Text, "yyyy/mm/dd") Then
                          MsgBox "Erro ao abrir arquivo de Ordem de Serviço. Chame o suporte tecnico.", vbExclamation + vbOKOnly, "Consistencia de Dados"
                          Exit Sub
                 End If

        S_Message "Gravando"
                  With rstOrdemServico
                       If Trim(txtIDOrdemServico.Text) = vbNullString Then
                          .AddNew
                          InclusaoOrcamento = True
                       Else
                          .Find "ID_OrdemServico = " & txtIDOrdemServico.Text
                          If Not .EOF And Not Arg Then
                                    If MsgBox("Ordem de Serviço já Cadastrada!" & vbCrLf & _
                                       "Deseja realmente alterar?", _
                                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                       "Pedido de Alteração.") = vbNo Then GoTo GoSToSave
                                    End If
                           End If
                           InclusaoOrcamento = False

                           CnnConexao.BeginTrans
                           If actDataEmissao.Text <> "" Then !DataEmissao = actDataEmissao.Text
                           If actDataAprovacao.Text <> "" Then !DataAprovacao = IIf(IsNull(actDataAprovacao.Text), Null, actDataAprovacao.Text)
                           If actDataPrevisao.Text <> "" Then !DataPrevisaoEntrega = IIf(IsNull(actDataPrevisao.Text), Null, actDataPrevisao.Text)
                           !ID_Empresa = EmpresaID
                           !ID_Vendedor = cboRepresentante.id
                           !ID_Cliente = IIf(Trim(txtIDCliente.Text) = vbNullString, 0, txtIDCliente.Text)
                           !Cliente = IIf(Trim(txtCliente.Text) = vbNullString, Null, txtCliente.Text)
                           !Contato = IIf(Trim(txtContato.Text) = vbNullString, Null, txtContato.Text)
                           !email = IIf(Trim(txtEmail.Text) = vbNullString, Null, txtEmail.Text)
                           !DataEntrada = IIf(Trim(actDataEntrada.Text) = vbNullString, Null, actDataEntrada.Text)
                           
                           !HoraEntrada = IIf(Trim(MaskHorarioEntrada.Text) = vbNullString, Null, MaskHorarioEntrada.Text)
                           !Medidor = IIf(Trim(txtMedidor.Text) = vbNullString, Null, txtMedidor.Text)
                           !NotaFiscalGarantia = IIf(Trim(txtNotaFiscalGarantia.Text) = vbNullString, Null, txtNotaFiscalGarantia.Text)
                           !DataNotaGarantia = IIf(Trim(actDataNotaGarantia.Text) = vbNullString, Null, actDataNotaGarantia.Text)
                           !ID_Mecanico = cboMecanico.id
                           !Equipamento = IIf(Trim(txtEquipamento.Text) = vbNullString, Null, txtEquipamento.Text)
                           !DefeitoApresentado = IIf(Trim(txtDefeitoApresentado.Text) = vbNullString, Null, txtDefeitoApresentado.Text)
                           !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                           !DataCancelamento = IIf(Trim(actDataCancelamento.Text) = vbNullString, Null, actDataCancelamento.Text)
                           !HoraCancelamento = IIf(Trim(makHorarioCancelamento.Text) = vbNullString, Null, makHorarioCancelamento.Text)
                           !MotivoCancelamento = IIf(Trim(txtMotivoCancelamento.Text) = vbNullString, Null, txtMotivoCancelamento.Text)
                           !ResponsavelCancelamento = IIf(Trim(txtResponsavelCancelamento.Text) = vbNullString, Null, txtResponsavelCancelamento.Text)
                           !ID_FormaPagamento = cboFormaPagamento.id
                           !FuncionarioQueBaixou = IIf(Trim(txtFuncionarioBaixouOS.Text) = vbNullString, Null, txtFuncionarioBaixouOS.Text)
                           !MotivoAcrescimo = IIf(Trim(txtMotivoAcrescimo.Text) = vbNullString, Null, txtMotivoAcrescimo.Text)
                           !MotivoDesconto = IIf(Trim(txtMotivoDesconto.Text) = vbNullString, Null, txtMotivoDesconto.Text)
                           
                           'CDbl(IIf(Trim(LabelTotalAcessorio.Caption) = vbNullString, "0", LabelTotalAcessorio.Caption))
                           !TotalServico = CDbl(IIf(Trim(txtTotalServicos.Text) = vbNullString, "0", txtTotalServicos.Text))
                           !TotalPecas = CDbl(IIf(Trim(txtTotalPecas.Text) = vbNullString, "0", txtTotalPecas.Text))
                           !ValorAcrescimo = CDbl(IIf(Trim(txtValorAcrescimo.Text) = vbNullString, "0", txtValorAcrescimo.Text))
                           !ValorDesconto = CDbl(IIf(Trim(txtValorDesconto.Text) = vbNullString, "0", txtValorDesconto.Text))
                           !TotalOrdemServico = CDbl(IIf(Trim(txtTotalOS.Text) = vbNullString, "0", txtTotalOS.Text))
                           !NotaFiscal = IIf(Trim(txtNotaFiscalVenda.Text) = vbNullString, Null, txtNotaFiscalVenda.Text)
                           !NotaFiscalServico = IIf(Trim(txtNotaFiscalServico.Text) = vbNullString, Null, txtNotaFiscalServico.Text)
                           !status = IIf(Trim(txtStatus.Text) = vbNullString, Null, txtStatus.Text)
                           !Elaborado = pUsuarioLogado
                           !FlagOSPropria = False
                           !FlagEmGarantia = OptGarantia(0).Value
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                           If InclusaoOrcamento Then .Requery

                           Let IDManutencao = !ID_OrdemServico
                       'End If
                     End With

                     Rem *** SERVIÇOS DA MANUTENÇÃO **************************
                       CnnConexao.Execute "Delete * from Eventos_OrdemServicoServicos Where ID_OrdemServico = " & IDManutencao
                     
                   
                       Dim AxContrato As String
                       S_Message "Gravando os detalhes do Pedido"
                                With MSHFlexGridServicos
                                     For CountDetalhes = 1 To .Rows - 1
                                         If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                              CnnConexao.Execute "Insert into Eventos_OrdemServicoServicos  (ID_OrdemServico, ID_Servico, Quantidade, ValorUnitario, ValorTotal, DataCadastro) " & _
                                                     "Values " & _
                                                     "(" & IDManutencao & ", " & .TextMatrix(CountDetalhes, 0) & ", " & .TextMatrix(CountDetalhes, 3) & ", " & Replace(Replace(.TextMatrix(CountDetalhes, 4), ".", ""), ",", ".") & ", " & Replace(Replace(.TextMatrix(CountDetalhes, 5), ".", ""), ",", ".") & ",'" & Date & "')"
                                   
                                         End If

                                       Next
                                 End With

                        Rem *** PEÇAS DA MANUTENÇÃO**************************
                          CnnConexao.Execute "Delete * from Eventos_OrdemServicoPecas Where ID_OrdemServico = " & IDManutencao
                          
                        S_Message "Gravando os detalhes do Pedido"
                                  Dim ValorReposicao As Double
                                  With MSHFlexGridPecas
                                         For CountDetalhes = 1 To .Rows - 1
                                         If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                              CnnConexao.Execute "Insert into Eventos_OrdemServicoPecas (ID_OrdemServico, ID_Peca, EstoqueAtual, Quantidade, ValorUnitario, ValorTotal, DataCadastro) " & _
                                                     "Values " & _
                                                     "(" & IDManutencao & ", " & .TextMatrix(CountDetalhes, 0) & ", " & IIf(.TextMatrix(CountDetalhes, 3) = "", 0, .TextMatrix(CountDetalhes, 3)) & ", " & .TextMatrix(CountDetalhes, 4) & ", " & Replace(Replace(.TextMatrix(CountDetalhes, 5), ".", ""), ",", ".") & ", " & Replace(Replace(.TextMatrix(CountDetalhes, 6), ".", ""), ",", ".") & ",'" & Date & "')"
                                   
                                         End If

                                       Next
                                  End With
                         Rem ***********************************************

                         'grava os dados da Fatura
'                         CnnConexao.Execute "Delete * from Vendas_OrcamentosFaturas " & _
'                                            "Where ID_orcamento = " & txtIDOrdemServico.Text
'
'                         For CountDetalhes = 1 To MSHFlexGrid.Rows - 1
'                                If MSHFlexGrid.TextMatrix(CountDetalhes, 1) <> vbNullString Then
'                                   Let IncluirFatura = "Insert Into Vendas_OrcamentosFaturas (ID_Empresa, ID_Orcamento, DataVencimento, Valor, DataCadastro) " & _
'                                                     "Values " & _
'                                                     "(" & EmpresaID & ", " & txtIDOrdemServico.Text & ", '" & MSHFlexGrid.TextMatrix(CountDetalhes, 1) & "', " & Replace(Replace(MSHFlexGrid.TextMatrix(CountDetalhes, 0), ".", ""), ",", ".") & ",'" & Date & "')"
'                                   CnnConexao.Execute (IncluirFatura)
'                                End If
'                         Next
                         'Recalcula o Valor de Reposição

'                         CnnConexao.Execute "Update Vendas_Orcamentos Set TotalReposicao = " & Replace(Replace(TotalReposicao, ".", ""), ",", ".") & _
'                                            " Where ID_Orcamento = " & IDOrcamento

   
                         CnnConexao.CommitTrans
                         MsgBox "Ordem de Serviço Atualizada com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                         rstOrdemServico.Close
                         Set rstOrdemServico = Nothing

                         Set rstOrdemServico = CreateObject("ADODB.RecordSet")
                         Set rstOrdemServico.ActiveConnection = CnnConexao
                             rstOrdemServico.Open sqlOrdemServico, , adOpenKeyset, adCmdTable
                             
                         SSTabOrdemServico.Tab = 0
                         vrtAutomatico.Text = IDManutencao

                       
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
         CnnConexao.RollbackTrans
         MsgBox "Houve um erro ao gravar a Ordem de Serviço. Verifique os dados informados!", vbExclamation + vbOKOnly, "Consistência de Dados"

        'rstOrdemServico.Close

        Set rstOrdemServico = CreateObject("ADODB.RecordSet")
        Set rstOrdemServico.ActiveConnection = CnnConexao
            rstOrdemServico.Open sqlOrdemServico, , adOpenKeyset, adCmdTable
    S_EndOFMessage

End Sub
Private Sub SCadastroCliente()
        Dim rstCadastroCliente As New ADODB.Recordset
        Dim IDAdicaoCliente As Integer
        
        If Not FOrdemServico("CepCadastroCliente") Then GoTo GoSToCadastroCliente
            
        If Trim(txtCnpjCliente.Text) <> vbNullString And Trim(txtNomeCliente.Text) <> vbNullString Then
               rstCadastroCliente.Open "Select * From Cadastro_Clientes Where ((Cadastro_Clientes.FlagExclusao)=False)", CnnConexao, adOpenKeyset, adCmdTable
               With rstCadastroCliente
                      .AddNew
                      !ID_Empresa = EmpresaID
                      !CNPJ = IIf(Trim(txtCnpjCliente.Text) = vbNullString, Null, txtCnpjCliente.Text)
                      !InscricaoEstadual = IIf(Trim(txtInscricaoEstadualCliente.Text) = vbNullString, Null, txtInscricaoEstadualCliente.Text)
                      !Nome = IIf(Trim(txtNomeCliente.Text) = vbNullString, Null, txtNomeCliente.Text)
                      !Fantasia = IIf(Trim(txtNomeCliente.Text) = vbNullString, Null, Left(txtNomeCliente.Text, 50))
                      !cep = IIf(Trim(MaskCepCliente.Text) = vbNullString, Null, MaskCepCliente.Text)
                      !Endereco = IIf(Trim(txtEnderecoCliente.Text) = vbNullString, Null, txtEnderecoCliente.Text)
                      !numero = IIf(Trim(txtNroCliente.Text) = vbNullString, Null, txtNroCliente.Text)
                      !Complemento = IIf(Trim(txtComplementoCliente.Text) = vbNullString, Null, txtComplementoCliente.Text)
                      !Bairro = IIf(txtBairroCliente.Text = vbNullString, Null, txtBairroCliente.Text)
                      !Cidade = IIf(txtCidadeCliente.Text = vbNullString, Null, txtCidadeCliente.Text)
                      !Estado = IIf(Trim(txtEstadoCliente.Text) = vbNullString, Null, txtEstadoCliente.Text)
                      !Telefone = IIf(Trim(txtTelefoneCliente.Text) = vbNullString, Null, txtTelefoneCliente.Text)
                      !Celular = IIf(Trim(txtCelularCliente.Text) = vbNullString, Null, txtCelularCliente.Text)
                      .Update
                      .Requery
                      IDAdicaoCliente = CnnConexao.Execute("Select max(ID_Cliente) From Cadastro_Clientes")(0).Value
                      rstCadastroCliente.Close
                      Set rstCadastroCliente = Nothing
               End With
               FrameCadastroClientes.Visible = False
               txtIDCliente.Text = IDAdicaoCliente
               txtCliente.Text = txtNomeCliente.Text
               cboRepresentante.SetFocus
        End If
        
        
GoSToCadastroCliente:
 
End Sub

Private Sub SToLastRegister()
         If F_NavigateRegister(rstOrdemServico, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
         If F_NavigateRegister(rstOrdemServico, MOVE_NEXT, Me) Then SToLoad
End Sub
               
Private Sub SToPreviousRegister()
         If F_NavigateRegister(rstOrdemServico, MOVE_PREVIOUS, Me) Then SToLoad
End Sub
               
Private Sub SToFirstRegister()
         If F_NavigateRegister(rstOrdemServico, MOVE_FIRST, Me) Then SToLoad
End Sub


Private Sub SToLoad()
                    
            On Error GoTo errGoSToLoad

            SToNew
        
            With rstOrdemServico
                    txtIDOrdemServico.Text = F_Zero(!ID_OrdemServico, 5)
                    If Not IsNull(!DataEmissao) Then actDataEmissao.Text = !DataEmissao
                    If Not IsNull(!DataAprovacao) Then actDataAprovacao.Text = !DataAprovacao
                    If Not IsNull(!DataPrevisaoEntrega) Then actDataPrevisao.Text = !DataPrevisaoEntrega
                    If Not IsNull(!ID_Vendedor) Then cboRepresentante.id = !ID_Vendedor
                    If Not IsNull(!ID_Cliente) Then txtIDCliente.Text = !ID_Cliente
                    If Not IsNull(!Cliente) Then txtCliente.Text = !Cliente
                    If Not IsNull(!Contato) Then txtContato.Text = !Contato
                    If Not IsNull(!email) Then txtEmail.Text = !email
                    If Not IsNull(!DataEntrada) Then actDataEntrada.Text = !DataEntrada
                    If Not IsNull(!HoraEntrada) Then MaskHorarioEntrada.Text = !HoraEntrada
                    If Not IsNull(!Medidor) Then txtMedidor.Text = !Medidor
                    If Not IsNull(!NotaFiscalGarantia) Then txtNotaFiscalGarantia.Text = !NotaFiscalGarantia
                    If Not IsNull(!DataNotaGarantia) Then actDataNotaGarantia.Text = !DataNotaGarantia
                    If Not IsNull(!ID_Mecanico) Then cboMecanico.id = !ID_Mecanico
                    If Not IsNull(!Equipamento) Then txtEquipamento.Text = !Equipamento
                    If Not IsNull(!DefeitoApresentado) Then txtDefeitoApresentado.Text = !DefeitoApresentado
                    If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                    If Not IsNull(!DataCancelamento) Then actDataCancelamento.Text = !DataCancelamento
                    If Not IsNull(!HoraCancelamento) Then makHorarioCancelamento.Text = !HoraCancelamento
                    If Not IsNull(!MotivoCancelamento) Then txtMotivoCancelamento.Text = !MotivoCancelamento
                    If Not IsNull(!HoraCancelamento) Then makHorarioCancelamento.Text = !HoraCancelamento
                    If Not IsNull(!ResponsavelCancelamento) Then txtResponsavelCancelamento.Text = !ResponsavelCancelamento
                    If Not IsNull(!ID_FormaPagamento) Then cboFormaPagamento.id = !ID_FormaPagamento
                    If Not IsNull(!FuncionarioQueBaixou) Then txtFuncionarioBaixouOS.Text = !FuncionarioQueBaixou
                    If Not IsNull(!MotivoAcrescimo) Then txtMotivoAcrescimo.Text = !MotivoAcrescimo
                    If Not IsNull(!MotivoDesconto) Then txtMotivoDesconto.Text = !MotivoDesconto
                    If Not IsNull(!TotalServico) Then txtTotalServicos.Text = Format(!TotalServico, cMaskCurrency)
                    If Not IsNull(!TotalPecas) Then txtTotalPecas.Text = Format(!TotalPecas, cMaskCurrency)
                    If Not IsNull(!ValorAcrescimo) Then txtValorAcrescimo.Text = Format(!ValorAcrescimo, cMaskCurrency)
                    If Not IsNull(!ValorDesconto) Then txtValorDesconto.Text = Format(!ValorDesconto, cMaskCurrency)
                    If Not IsNull(!TotalOrdemServico) Then txtTotalOS.Text = Format(!TotalOrdemServico, cMaskCurrency)
                    If Not IsNull(!NotaFiscal) Then txtNotaFiscalVenda.Text = !NotaFiscal
                    If Not IsNull(!NotaFiscalServico) Then txtNotaFiscalServico.Text = !NotaFiscalServico
                    If Not IsNull(!NumeroFatura) Then txtFatura.Text = !NumeroFatura
                    If Not IsNull(!DataFatura) Then txtDataFatura.Text = !DataFatura
                    If Not IsNull(!Elaborado) Then vrtElaborado.Text = !Elaborado
                    If Not IsNull(!FlagEmGarantia) Then
                        If !FlagEmGarantia Then
                            OptGarantia(0).Value = 1
                        Else
                            OptGarantia(1).Value = 1
                        End If
                    End If
                    If Not IsNull(!status) Then txtStatus.Text = !status
                    If txtFatura.Text <> "" Then
                           mcroundbuttonMenu(19).Enabled = True
                    Else
                           mcroundbuttonMenu(19).Enabled = False
                    End If
                    If txtStatus.Text = "FATURADA" Or txtStatus.Text = "CANCELADA" Then
                       mcroundbuttonMenu(14).Enabled = False
                    Else
                        mcroundbuttonMenu(14).Enabled = True
                    End If
                    If txtStatus.Text = "ENCERRADA" Then
                          mcroundbuttonMenu(7).Enabled = False
                          mcroundbuttonMenu(21).Enabled = False
                    End If
                    'If !FlagCancelada Then txtStatus.Text = "CANCELADA"
                    
            End With
            
            SCarregaServicos txtIDOrdemServico.Text
            SCarregaPecas txtIDOrdemServico.Text
            SCalculoOrdemServico
            
            actDataEmissao.SetFocus
        
errGoSToLoad:
        S_EndOFMessage
End Sub

Private Sub SCarregaServicos(argID As Long)
        Dim rstLoadServicos As New ADODB.Recordset
        Dim cmdLoadServicos As New ADODB.Command
         
         STituloGradeServico
         
         Set cmdLoadServicos.ActiveConnection = CnnConexao
             cmdLoadServicos.CommandText = "SP_ReturnOrdemServicoServicos"
         Set rstLoadServicos = cmdLoadServicos.Execute(, argID, adCmdStoredProc)
         With rstLoadServicos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   
                   Do While Not .EOF
                       If !ID_Servico > 0 Then
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 0) = !ID_Servico
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 3) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 4) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 5) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 6) = !ID_OrdemServicoServicos
                            S_FlexGridColor MSHFlexGridServicos
                            MSHFlexGridServicos.AddItem vbNullString
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstLoadServicos = Nothing
                Set cmdLoadServicos = Nothing
         End With
         
End Sub

Private Sub SCarregaPecas(argID As Long)
        Dim rstLoadPecas As New ADODB.Recordset
        Dim cmdLoadPecas As New ADODB.Command
         
         STituloGradePeca
         
         Set cmdLoadPecas.ActiveConnection = CnnConexao
             cmdLoadPecas.CommandText = "SP_ReturnOrdemServicoPecas"
         Set rstLoadPecas = cmdLoadPecas.Execute(, argID, adCmdStoredProc)
         With rstLoadPecas
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   
                   Do While Not .EOF
                       If !ID_Peca > 0 Then
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 0) = !ID_Peca
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 3) = IIf(IsNull(!EstoqueAtual), vbNullString, !EstoqueAtual)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 4) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 5) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 6) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 7) = !ID_OrdemServicoPecas
                            S_FlexGridColor MSHFlexGridPecas
                            MSHFlexGridPecas.AddItem vbNullString
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstLoadPecas = Nothing
                Set cmdLoadPecas = Nothing
         End With
         
End Sub
Private Sub SToExit()
        Unload Me
End Sub

Private Sub actDataAprovacao_GotFocus()
        With actDataAprovacao
             '.SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataAprovacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actDataPrevisao.SetFocus
End Sub

Private Sub actDataAprovacao_LostFocus()
        actDataAprovacao.BackColor = IniColorLostFocus
End Sub


Private Sub actDataCancelamento_GotFocus()
        With actDataEmissao
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataCancelamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then makHorarioCancelamento.SetFocus
End Sub

Private Sub actDataCancelamento_LostFocus()
        actDataCancelamento.BackColor = IniColorLostFocus
End Sub

Private Sub actDataEmissao_GotFocus()
        With actDataEmissao
             '.SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataEmissao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actDataAprovacao.SetFocus
End Sub

Private Sub actDataEmissao_LostFocus()
        actDataEmissao.BackColor = IniColorLostFocus
End Sub



Private Sub actDataEntrada_GotFocus()
         With actDataEntrada
             '.SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataEntrada_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then MaskHorarioEntrada.SetFocus
End Sub

Private Sub actDataEntrada_LostFocus()
        actDataEntrada.BackColor = IniColorLostFocus
End Sub

Private Sub actDataNotaGarantia_GotFocus()
        With actDataNotaGarantia
             '.SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataNotaGarantia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then cboMecanico.SetFocus
End Sub

Private Sub actDataNotaGarantia_LostFocus()
        actDataNotaGarantia.BackColor = IniColorLostFocus
End Sub

Private Sub actDataPrevisao_GotFocus()
        With actDataPrevisao
             '.SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataPrevisao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCliente.SetFocus
End Sub

Private Sub actDataPrevisao_LostFocus()
        actDataPrevisao.BackColor = IniColorLostFocus
End Sub

Private Sub butCep_Click()
        If MaskCepCliente.Text <> "_____-___" Then
                F_Cep F_OnlyNumbers(MaskCepCliente.Text)
                If CEP_Retorno = "1" Then
                     If Not IsNull(CEP_Rua) Then txtEnderecoCliente.Text = CEP_Logradouro
                     If Not IsNull(CEP_Bairro) Then txtBairroCliente.Text = CEP_Bairro
                     If Not IsNull(CEP_Cidade) Then txtCidadeCliente.Text = CEP_Cidade
                     If Not IsNull(CEP_Estado) Then txtEstadoCliente.Text = CEP_Estado
                     txtEnderecoCliente.SetFocus
                Else
                     S_ErroBox "CEP não encontrado na base dos Correios.", _
                               "Informe um CEP existente.", _
                               "Validação de CEP"
                     MaskCepCliente.SetFocus
                End If
        End If
End Sub

Private Sub CboFormaPagamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtFuncionarioBaixouOS.SetFocus
End Sub

Private Sub cboMecanico_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEquipamento.SetFocus
End Sub

Private Sub cboRepresentante_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtContato.SetFocus
End Sub

Private Sub cmdConsultaClientes_Click()
        With ToolsSensitiveSearchCadastros
                .PassVarWhoForm = Me.Name
                .PassVarWhoField = "Cliente"
                .Show
        End With
End Sub

Private Sub cmdConsultaEquipamento_Click()
        With ToolsSensitiveSearchCadastros
                .PassVarWhoForm = Me.Name
                .PassVarWhoField = "Equipamento"
                .Show
        End With
End Sub

Private Sub cmdPecas_Click()
        With ToolsSensitiveSearchCadastros
            .PassVarWhoForm = Me.Name
            .PassVarWhoField = "Pecas"
            .Show
       End With
End Sub

Private Sub cmdServico_Click()
        With ToolsSensitiveSearchCadastros
            .PassVarWhoForm = Me.Name
            .PassVarWhoField = "Servicos"
            .Show
       End With
End Sub

Private Sub ComboBanco_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboNaturezaOperacao.SetFocus
End Sub

Private Sub ComboNaturezaOperacao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtObservacaoFatura.SetFocus
End Sub

Private Sub ComboSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboBanco.SetFocus
End Sub

Private Sub CommandButtonCadaster_Click(Index As Integer)
        FrameCadastroClientes.Visible = True
        FrameCadastroClientes.Top = 820
        txtCnpjCliente.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_CenterFormsSon HBSLoc, Me, 800
        Show
        Me.Top = 60
        S_BackColor Me

        Let sqlOrdemServico = "Select * From Eventos_OrdemServico " & _
                              "Where FlagOSPropria = false and FlagExclusao=False  " & _
                              "order by ID_OrdemServico"

        Set rstOrdemServico = CreateObject("ADODB.RecordSet")
        Set rstOrdemServico.ActiveConnection = CnnConexao
            rstOrdemServico.Open sqlOrdemServico, , adOpenKeyset, adCmdTable
            
        SCombos
        SSTabOrdemServico.Tab = 0
        STituloGradePeca
        STituloGradeServico
        actDataEmissao.Text = Date
        actDataEmissao.SetFocus
        
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstOrdemServico.Close
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
        End Select
End Sub

Private Sub STituloGradePeca()
            With MSHFlexGridPecas
                       .Clear: .Rows = 2: .Cols = 8: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Codigo": .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Descrição": .ColWidth(2) = 6700: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Estoque": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignRightCenter
                       .Col = 4: .Text = "Qtde": .ColWidth(4) = 1500: .ColAlignment(4) = flexAlignRightCenter
                       .Col = 5: .Text = "Valor Unitario": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignRightCenter
                       .Col = 6: .Text = "Valor Total": .ColWidth(6) = 1750: .ColAlignment(6) = flexAlignRightCenter
                       .Col = 7: .ColWidth(7) = 0
                       .Row = 1: .Col = 2
            End With
End Sub
Private Sub STituloGradeServico()
           With MSHFlexGridServicos
                       .Clear: .Rows = 2: .Cols = 7: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Codigo": .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Serviço": .ColWidth(2) = 8500: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Qtde": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignRightCenter
                       .Col = 4: .Text = "Valor Unitario": .ColWidth(4) = 1500: .ColAlignment(4) = flexAlignRightCenter
                       .Col = 5: .Text = "Valor Total": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignRightCenter
                       .Col = 6: .ColWidth(6) = 0
                       .Row = 1: .Col = 2
            End With
End Sub

Private Sub makHorarioCancelamento_GotFocus()
        With makHorarioCancelamento
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub makHorarioCancelamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               txtMotivoCancelamento.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub makHorarioCancelamento_LostFocus()
        makHorarioCancelamento.BackColor = IniColorLostFocus
End Sub

Private Sub MaskCepCliente_GotFocus()
       With MaskCepCliente
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
        
End Sub

Private Sub MaskCepCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEnderecoCliente.SetFocus
End Sub

Private Sub MaskCepCliente_LostFocus()
         MaskCepCliente.BackColor = IniColorLostFocus
End Sub

Private Sub MaskHorarioEntrada_GotFocus()
        With MaskHorarioEntrada
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub MaskHorarioEntrada_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               txtMedidor.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub MaskHorarioEntrada_LostFocus()
        MaskHorarioEntrada.BackColor = IniColorLostFocus
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
          Select Case Index
                   Case 21: SEncerrar
                          
                   Case 20
                           If txtStatus.Text = "ENCERRADO" Or txtStatus.Text = "CANCELADO" Then
                                 S_ErroBox "Ordem de Serviço já Encerrado ou Cancelado. Não pode gerar Nota Fiscal. ", _
                                           "Verifique o Status do Contrato.", _
                                           "Validação de Campo..."
                                  Exit Sub
                           End If
                    
                           FaturamentoNfe.Show
                           FaturamentoNfe.txtOrdemServico.Text = txtIDOrdemServico.Text
                           FaturamentoNfe.CboNaturezaOperacao.id = 564
                           FaturamentoNfe.cboTipoOperacaoDestino.id = 1
                           FaturamentoNfe.CboPesquisar.id = 1
                           FaturamentoNfe.txtInformacoesComplementaresContribuinte.Text = FaturamentoNfe.txtInformacoesComplementaresContribuinte.Text & "ORDEM SERVIÇO: " & F_Zero(txtIDOrdemServico.Text, 5)
                           If Len(FaturamentoNfe.txtCnpjCliente.Text) <= 14 Then FaturamentoNfe.ChkClienteIsento.Value = 1
                           SToExit
                   Case 19: ReimprimirFatura
                   Case 18: FrameCadastroClientes.Visible = False
                   Case 17: SCadastroCliente
                   Case 16: SGerarFatura
                   Case 15: FrameFaturar.Visible = False
                   Case 14
                           If Len(Trim(txtFatura.Text)) > 0 Then
                                S_ErroBox "Esta Ordem de Serviço já gerou fatura. Não pode gerar mais de uma fatura.", _
                                          "Fatura Gerada.", _
                                          "Validação de Campo..."
                                Exit Sub
                          End If
                          If Trim(txtIDOrdemServico.Text) = vbNullString Then
                               S_ErroBox "Sem Ordem de Serviço ativa...", _
                                        "Para gerar Fatura é necessário que a Ordem de Serviço esteja ativa em tela.", _
                                        "Consistência de Dados..."
                               Exit Sub
                          End If
                          If txtTotalOS.Text = 0 Then
                               S_ErroBox "Ordem de Serviço sem valor...", _
                                         "Para gerar Fatura é necessário que a Ordem de Serviço tenha valor informado.", _
                                         "Consistência de Dados..."
                               Exit Sub
                          End If
                          FrameFaturar.Visible = True: FrameFaturar.Top = 0: txtCondicoesPagamento.SetFocus
                   Case 13: StoExcluiPeca
                   Case 12: StoInsertPeca
                   Case 11: StoExcluiServico
                   Case 10: StoInsertServico
                   Case 9: SToExit
                   Case 8: SToNew
                   Case 7: SToSave True
                   Case 6: SToExclude
                   Case 5: SToSearch
                   Case 4: SToReport
                   Case 3: SToLastRegister
                   Case 2: SToNextRegister
                   Case 1: SToPreviousRegister
                   Case 0: SToFirstRegister
         End Select
End Sub
Private Sub StoExcluiServico()
              
            If txtLinhaGridServico.Text = vbNullString Then
                  S_ErroBox "Não há serviço para Excluir.", _
                            "Para excluir o serviço clique 2 vezes na grade para carregar o dados do Serviço.", _
                            "Validação de Dados"
                   Exit Sub
            
            End If

             If MsgBox(vbCrLf & "Deseja Realmente exluir este Serviço?", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridPeca

             S_Message "Excluindo da grade..."
             CnnConexao.Execute "Delete from Eventos_OrdemServicoServicos " & _
                                "Where ID_Servico = " & IDServico & _
                                " and ID_OrdemServico = " & txtIDOrdemServico.Text
            SToNewServico
            SCarregaServicos txtIDOrdemServico.Text
            SCalculoOrdemServico
GoMSHFlexGridPeca:
            S_EndOFMessage
End Sub
Private Sub StoExcluiPeca()
              
            If txtLinhaGridPeca.Text = vbNullString Then
                  S_ErroBox "Não há Peça para Excluir.", _
                            "Para excluir a Peça clique 2 vezes na grade para carregar o dados do Patrimonio.", _
                            "Validação de Dados"
                   Exit Sub
            
            End If

             If MsgBox(vbCrLf & "Deseja Realmente exluir esta Peça?", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridPeca

             S_Message "Excluindo da grade..."
             CnnConexao.Execute "Delete from Eventos_OrdemServicoPecas " & _
                                "Where ID_Peca = " & IDPeca & _
                                " and ID_OrdemServico = " & txtIDOrdemServico.Text
            SToNewPeca
            SCarregaPecas txtIDOrdemServico.Text
            SCalculoOrdemServico
GoMSHFlexGridPeca:
            S_EndOFMessage
End Sub
Private Sub SEncerrar()

        If Trim(txtIDOrdemServico.Text) = vbNullString Then
            S_ErroBox "Sem Ordem de Serviço ativa...", _
                     "Para poder excluir é necessário que a Ordem de Serviço esteja ativa em tela.", _
                     "Exclusão cancelada..."
            S_EndOFMessage
            Exit Sub
        End If
        If txtStatus.Text = "ENCERRADO" Or txtStatus.Text = "CANCELADO" Then
              S_ErroBox "Ordem de Serviço já EncerradA ou Cancelada. ", _
                        "Verifique o Status do Contrato.", _
                        "Validação de Campo..."
               Exit Sub
        End If
        If MsgBox("Deseja realmente Encerrar essa Ordem de Serviço?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then Exit Sub
                    
        S_Message "Encerrando O.S de Terceiros..."
        With rstOrdemServico
             !FlagEncerrada = 1
             !status = "ENCERRADA"
             !LoginExclusao = NomeUsuario
             !DataExclusao = Date
        End With
        txtStatus.Text = "ENCERRADA"
        MsgBox "Ordem de Serviço Encerrada com Sucesso.", vbExclamation + vbOKOnly, "Consistencia de Dados"
        S_EndOFMessage
End Sub


Private Sub SToExclude()
        
        On Error GoTo errGoSToExclude

        Dim Flag As Boolean
        
        If Trim(txtIDOrdemServico.Text) = vbNullString Then
           S_ErroBox "Sem Ordem de Serviço ativa...", _
                    "Para poder excluir é necessário que a Ordem de Serviço esteja ativa em tela.", _
                    "Exclusão cancelada..."
           S_EndOFMessage
           Exit Sub
        End If
                    
        If MsgBox("Deseja realmente Excluir esta Ordem de Serviço?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then Exit Sub
                    
        S_Message "Excluindo registro..."
        CnnConexao.Execute "Delete * from Eventos_OrdemServico Where ID_OrdemServico = " & txtIDOrdemServico.Text
        
        SToNew

errGoSToExclude:
        S_EndOFMessage
End Sub
       
Private Sub SToNew()
       
        On Error GoTo errGoSToNew
        
        S_Message "Limpando campos para novas entradas..."
        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        mcroundbuttonMenu(21).Enabled = True
        mcroundbuttonMenu(7).Enabled = True
        actDataAprovacao.Text = vbNullString
        actDataPrevisao.Text = vbNullString
        actDataEntrada.Text = vbNullString
        actDataNotaGarantia.Text = vbNullString
        actDataCancelamento.Text = vbNullString
        
        txtStatus.Text = "EM ANDAMENTO"
        IDServico = 0
        IDPeca = 0
        txtValorAcrescimo.Text = 0
        txtValorDesconto.Text = 0
        txtTotalServicos.Text = 0
        txtTotalPecas.Text = 0
        txtTotalOS.Text = 0
        STituloGradePeca
        STituloGradeServico
        actDataEmissao.Text = Date
        actDataEmissao.SetFocus
        
errGoSToNew:
        S_EndOFMessage
End Sub
Private Sub SToNewServico()
         txtCodigoServico.Text = vbNullString
         txtServico.Text = vbNullString
         txtQuantidadeServico.Text = vbNullString
         txtValorUnitarioServico.Text = vbNullString
         txtValorTotalServico.Text = vbNullString
         txtCodigoServico.SetFocus
End Sub
Private Sub SToNewPeca()
         txtCodigoPeca.Text = vbNullString
         txtPeca.Text = vbNullString
         txtEstoqueAtual.Text = 0
         txtQuantidadePeca.Text = vbNullString
         txtValorUnitarioPeca.Text = vbNullString
         txtValorTotalPeca.Text = vbNullString
         txtCodigoPeca.SetFocus
End Sub
Private Sub SToReport()
On Error Resume Next
       If txtIDOrdemServico.Text = vbNullString Then Exit Sub
       
       'Insere Servicos e Peças no arquivo temporario
       StoCarregaServicosPecas
         
       Sleep 3000
        
       If rstOrdemServico.RecordCount > 0 Then rstOrdemServico.MoveFirst
       rstOrdemServico.Find "ID_OrdemServico = " & txtIDOrdemServico.Text
       If Not rstOrdemServico.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptOrdemServicoNew.rpt")

                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = "{Eventos_OrdemServico.FlagExclusao}=False " & _
                                                                " and {Eventos_OrdemServico.ID_OrdemServico} = " & txtIDOrdemServico.Text
                        ToolsIimpression.CRViewerRelatorios.Refresh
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


Private Sub MSHFlexGridPecas_DblClick()

        With MSHFlexGridPecas
            IDPeca = .TextMatrix(.Row, 0)
            txtCodigoPeca.Text = .TextMatrix(.Row, 1)
            txtPeca.Text = .TextMatrix(.Row, 2)
            txtEstoqueAtual.Text = .TextMatrix(.Row, 3)
            txtQuantidadePeca.Text = Format(.TextMatrix(.Row, 4), cMaskCurrency)
            txtValorUnitarioPeca.Text = Format(.TextMatrix(.Row, 5), cMaskCurrency)
            txtValorTotalPeca.Text = .TextMatrix(.Row, 6)
            txtLinhaGridPeca.Text = .Row
        End With
        txtCodigoPeca.SetFocus
End Sub



Private Sub MSHFlexGridServicos_DblClick()
         With MSHFlexGridServicos
            IDServico = .TextMatrix(.Row, 0)
            txtCodigoServico.Text = .TextMatrix(.Row, 1)
            txtServico.Text = .TextMatrix(.Row, 2)
            txtQuantidadeServico.Text = .TextMatrix(.Row, 3)
            txtValorUnitarioServico.Text = Format(.TextMatrix(.Row, 4), cMaskCurrency)
            txtValorTotalServico.Text = Format(.TextMatrix(.Row, 5), cMaskCurrency)
            txtLinhaGridServico.Text = .Row
        End With
        txtCodigoServico.SetFocus
End Sub

Private Sub txtBairroCliente_GotFocus()
        With txtBairroCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtBairroCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtCidadeCliente.SetFocus
End Sub

Private Sub txtBairroCliente_LostFocus()
        txtBairroCliente.BackColor = IniColorLostFocus
End Sub


Private Sub txtCelularCliente_GotFocus()
         With txtCelularCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCelularCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(17).SetFocus
End Sub

Private Sub txtCelularCliente_LostFocus()
        txtCelularCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtCidadeCliente_GotFocus()
        With txtCidadeCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCidadeCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEstadoCliente.SetFocus
End Sub

Private Sub txtCidadeCliente_LostFocus()
        txtCidadeCliente.BackColor = IniColorLostFocus
End Sub


Private Sub txtCliente_GotFocus()
        With txtCliente
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then cboRepresentante.SetFocus
End Sub

Private Sub txtCliente_LostFocus()
        txtCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtCnpjCliente_GotFocus()
        With txtCnpjCliente
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCnpjCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FOrdemServico("Cnpj") Then
                Dim rstCadastroCliente As New ADODB.Recordset
                Dim cmdCadastroCliente As New ADODB.Command
                
                Set cmdCadastroCliente.ActiveConnection = CnnConexao
                    cmdCadastroCliente.CommandText = "SP_ReturnConsisteClientes"
                Set rstCadastroCliente = cmdCadastroCliente.Execute(, txtCnpjCliente.Text, adCmdStoredProc)
                If rstCadastroCliente.RecordCount > 0 Then
                       S_ErroBox "Já existe um cliente com este CNPJ ou CPF.", _
                                  "Cliente já cadastrado.", _
                                  "Validação de Campo..."
                       Exit Sub
                End If
                Set rstCadastroCliente = Nothing
                Set cmdCadastroCliente = Nothing
                txtInscricaoEstadualCliente.SetFocus
           End If
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCnpjCliente_LostFocus()
        txtCnpjCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtCodigoPeca_GotFocus()
        With txtCodigoPeca
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigoPeca_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
                    Let SqlView = "Select * from Cadastro_Peças where Codigo = '" & txtCodigoPeca.Text & "' and FlagExclusao = False"
                    Set rstPeças = CreateObject("ADODB.Recordset")
                    Set rstPeças.ActiveConnection = CnnConexao
                        rstPeças.Open SqlView, , adOpenForwardOnly, adLockReadOnly
                    With rstPeças
                        If .RecordCount > 0 Then
                           IDPeca = !ID_Peça
                           txtCodigoPeca.Text = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                           txtPeca = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                           txtEstoqueAtual.Text = IIf(IsNull(!EstoqueInicial), 0, !EstoqueInicial) + IIf(IsNull(!EstoqueEntrada), 0, !EstoqueEntrada) - IIf(IsNull(!EstoqueSaida), 0, !EstoqueSaida)
                           If txtQuantidadePeca.Text = "" Then txtQuantidadePeca.Text = 1
                           txtValorUnitarioPeca.Text = IIf(IsNull(!PrecoVenda), 0, Format(!PrecoVenda, cMaskCurrency))
                        Else
                           S_ErroBox "Codigo da Peça não foi localizado", _
                                     "Verifique se houve o cadastro deste Codigo.", _
                                     "Validação de Campo..."
                           txtCodigoPeca.SetFocus
                           Exit Sub
                        End If
                        txtQuantidadePeca.SetFocus
                        Set rstPeças = Nothing
                End With
        End If
        
End Sub

Private Sub txtCodigoPeca_LostFocus()
        txtCodigoPeca.BackColor = IniColorLostFocus
End Sub

Private Sub txtCodigoServico_GotFocus()
        With txtCodigoServico
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigoServico_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                    txtCodigoServico.Text = F_Zero(txtCodigoServico.Text, 4)
                    Let SqlView = "Select * from Cadastro_Servicos where Codigo = '" & txtCodigoServico.Text & "' and FlagExclusao = False"
                    Set rstServicos = CreateObject("ADODB.Recordset")
                    Set rstServicos.ActiveConnection = CnnConexao
                        rstServicos.Open SqlView, , adOpenForwardOnly, adLockReadOnly
                    With rstServicos
                        If .RecordCount > 0 Then
                           IDServico = !ID_Servico
                           txtServico = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                           If txtQuantidadeServico.Text = "" Then txtQuantidadeServico.Text = 1
                           txtValorUnitarioServico.Text = IIf(IsNull(!Valor), 0, Format(!Valor, cMaskCurrency))
                        Else
                           S_ErroBox "Serviço não foi localizado", _
                                     "Verifique se houve o cadastro deste Codigo.", _
                                     "Validação de Campo..."
                           txtCodigoServico.SetFocus
                           Exit Sub
                        End If
                        Set rstServicos = Nothing
                        Set cmdServicos = Nothing
                End With
                txtQuantidadeServico.SetFocus
        End If
        
End Sub

Private Sub txtCodigoServico_LostFocus()
        txtCodigoServico.BackColor = IniColorLostFocus
End Sub

Private Sub txtComplementoCliente_GotFocus()
         With txtComplementoCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtComplementoCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBairroCliente.SetFocus
End Sub

Private Sub txtComplementoCliente_LostFocus()
        txtComplementoCliente.BackColor = IniColorLostFocus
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

Private Sub txtContato_GotFocus()
        With txtContato
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtContato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEmail.SetFocus
End Sub

Private Sub txtContato_LostFocus()
        txtContato.BackColor = IniColorLostFocus
End Sub



Private Sub txtDefeitoApresentado_GotFocus()
         With txtDefeitoApresentado
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDefeitoApresentado_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObservacao.SetFocus
End Sub

Private Sub txtDefeitoApresentado_LostFocus()
        txtDefeitoApresentado.BackColor = IniColorLostFocus
End Sub

Private Sub txtEmail_GotFocus()
        With txtEmail
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actDataEntrada.SetFocus
End Sub

Private Sub txtEmail_LostFocus()
        txtEmail.BackColor = IniColorLostFocus
End Sub


Private Sub txtEnderecoCliente_GotFocus()
        With txtEnderecoCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEnderecoCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNroCliente.SetFocus
End Sub

Private Sub txtEnderecoCliente_LostFocus()
         txtEnderecoCliente.BackColor = IniColorLostFocus
End Sub


Private Sub txtEquipamento_GotFocus()
        With txtEquipamento
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEquipamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtDefeitoApresentado.SetFocus
End Sub

Private Sub txtEquipamento_LostFocus()
        txtEquipamento.BackColor = IniColorLostFocus
End Sub


Private Sub txtEstadoCliente_GotFocus()
         With txtEstadoCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEstadoCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtTelefoneCliente.SetFocus
End Sub

Private Sub txtEstadoCliente_LostFocus()
          txtEstadoCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtFuncionarioBaixouOS_GotFocus()
        With txtFuncionarioBaixouOS
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtFuncionarioBaixouOS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValorAcrescimo.SetFocus
End Sub

Private Sub txtFuncionarioBaixouOS_LostFocus()
        txtFuncionarioBaixouOS.BackColor = IniColorLostFocus
End Sub


Private Sub txtIDOrdemServico_KeyPress(KeyAscii As Integer)
        If txtIDOrdemServico.Text = "" Then Exit Sub
        With rstOrdemServico
             If .RecordCount > 0 Then .MoveFirst
                .Find "ID_OrdemServico= " & txtIDOrdemServico.Text
                If Not .EOF Then SToLoad
        End With
End Sub

Private Sub txtInscricaoEstadualCliente_GotFocus()
        With txtInscricaoEstadualCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtInscricaoEstadualCliente_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtNomeCliente.SetFocus
End Sub

Private Sub txtInscricaoEstadualCliente_LostFocus()
         txtInscricaoEstadualCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtMedidor_GotFocus()
         With txtMedidor
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtMedidor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNotaFiscalGarantia.SetFocus
End Sub

Private Sub txtMedidor_LostFocus()
        txtMedidor.BackColor = IniColorLostFocus
End Sub


Private Sub txtMotivoCancelamento_GotFocus()
        With txtMotivoCancelamento
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtMotivoCancelamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtResponsavelCancelamento.SetFocus
End Sub

Private Sub txtMotivoCancelamento_LostFocus()
        txtMotivoCancelamento.BackColor = IniColorLostFocus
End Sub

Private Sub txtNomeCliente_GotFocus()
        With txtNomeCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         
End Sub

Private Sub txtNomeCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then MaskCepCliente.SetFocus
End Sub

Private Sub txtNomeCliente_LostFocus()
          txtNomeCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtNotaFiscalGarantia_GotFocus()
        With txtNotaFiscalGarantia
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNotaFiscalGarantia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actDataNotaGarantia.SetFocus
End Sub

Private Sub txtNotaFiscalGarantia_LostFocus()
        txtNotaFiscalGarantia.BackColor = IniColorLostFocus
End Sub

Private Sub txtNotaFiscalServico_GotFocus()
        With txtNotaFiscalServico
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNotaFiscalServico_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave True
End Sub

Private Sub txtNotaFiscalServico_LostFocus()
        txtNotaFiscalServico.BackColor = IniColorLostFocus
End Sub

Private Sub txtNotaFiscalVenda_GotFocus()
        With txtNotaFiscalVenda
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNotaFiscalVenda_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtNotaFiscalServico.SetFocus
End Sub

Private Sub txtNotaFiscalVenda_LostFocus()
        txtNotaFiscalVenda.BackColor = IniColorLostFocus
End Sub

Private Sub txtNroCliente_GotFocus()
        With txtNroCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         
End Sub

Private Sub txtNroCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtComplementoCliente.SetFocus
End Sub

Private Sub txtNroCliente_LostFocus()
        txtNroCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacao_GotFocus()
        With txtObservacao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabOrdemServico.Tab = 1
           txtCodigoServico.SetFocus
        End If
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacaoFatura_GotFocus()
        With txtObservacaoFatura
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObservacaoFatura_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(16).SetFocus
End Sub

Private Sub txtObservacaoFatura_LostFocus()
        txtObservacaoFatura.BackColor = IniColorLostFocus
End Sub

Private Sub txtQuantidadePeca_GotFocus()
         With txtQuantidadePeca
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtQuantidadePeca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtQuantidadePeca.Text = "" Then txtQuantidadePeca.Text = 1
             txtValorUnitarioPeca.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtQuantidadePeca_LostFocus()
        txtQuantidadePeca.BackColor = IniColorLostFocus
End Sub

Private Sub txtQuantidadeServico_GotFocus()
        With txtQuantidadeServico
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtQuantidadeServico_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtQuantidadeServico.Text = "" Then txtQuantidadeServico.Text = 1
             txtValorUnitarioServico.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtQuantidadeServico_LostFocus()
        txtQuantidadeServico.BackColor = IniColorLostFocus
End Sub



Private Sub txtResponsavelCancelamento_GotFocus()
        With txtResponsavelCancelamento
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtResponsavelCancelamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            SSTabOrdemServico.Tab = 1
            'txtServiço.SetFocus
        End If
End Sub

Private Sub txtResponsavelCancelamento_LostFocus()
        txtResponsavelCancelamento.BackColor = IniColorLostFocus
End Sub


Private Sub txtTelefoneCliente_GotFocus()
        With txtTelefoneCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTelefoneCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCelularCliente.SetFocus
End Sub

Private Sub txtTelefoneCliente_LostFocus()
        txtTelefoneCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorAcrescimo_GotFocus()
        With txtValorAcrescimo
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorAcrescimo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtValorAcrescimo.Text = "" Then txtValorAcrescimo.Text = 0
             txtValorAcrescimo.Text = Format(txtValorAcrescimo.Text, cMaskCurrency)
             txtMotivoAcrescimo.SetFocus
             'GRAVAR PEÇA NA GRADE
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtValorAcrescimo_LostFocus()
        txtMotivoAcrescimo.BackColor = IniColorLostFocus
End Sub


Private Sub txtValorDesconto_GotFocus()
        With txtValorDesconto
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorDesconto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtValorDesconto.Text = "" Then txtValorDesconto.Text = 0
             txtValorDesconto.Text = Format(txtValorDesconto.Text, cMaskCurrency)
             txtMotivoDesconto.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtValorDesconto_LostFocus()
        txtValorDesconto.BackColor = IniColorLostFocus
End Sub





Private Sub txtValorTotalPeca_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then StoInsertPeca
End Sub

Private Sub txtValorTotalServico_GotFocus()
         With txtValorTotalServico
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorTotalServico_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then StoInsertServico
End Sub

Private Sub txtValorTotalServico_LostFocus()
         txtValorTotalServico.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorUnitarioPeca_GotFocus()
        With txtValorUnitarioPeca
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorUnitarioPeca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtValorUnitarioPeca.Text = "" Then txtValorUnitarioPeca.Text = 0
             txtValorUnitarioPeca.Text = Format(txtValorUnitarioPeca.Text, cMaskCurrency)
             txtValorTotalPeca.SetFocus
             'GRAVAR PEÇA NA GRADE
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtValorUnitarioPeca_LostFocus()
        txtValorUnitarioPeca.BackColor = IniColorLostFocus
        txtValorTotalPeca.Text = Format(txtValorUnitarioPeca.Text * txtQuantidadePeca.Text, cMaskCurrency)
End Sub

Private Sub txtValorUnitarioServico_GotFocus()
        With txtValorUnitarioServico
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorUnitarioServico_KeyPress(KeyAscii As Integer)

        If KeyAscii = vbKeyReturn Then
             If txtValorUnitarioServico.Text = "" Then txtValorUnitarioServico.Text = 0
             txtValorUnitarioServico.Text = Format(txtValorUnitarioServico.Text, cMaskCurrency)
             txtValorTotalServico.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtValorUnitarioServico_LostFocus()
On Error Resume Next
        txtValorUnitarioServico.BackColor = IniColorLostFocus
        txtValorTotalServico.Text = Format(txtValorUnitarioServico.Text * txtQuantidadeServico.Text, cMaskCurrency)
End Sub

Private Sub vrtAutomatico_Change()
         If vrtAutomatico.Text = "" Then Exit Sub
        With rstOrdemServico
             If .RecordCount > 0 Then .MoveFirst
                .Find "ID_OrdemServico = " & vrtAutomatico.Text
                If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SGerarFatura()
         
        On Error GoTo SErrorGerarFatura
        
        Dim CountGrid As Integer
        Dim GerouFatura As Boolean
        
        
        If MSHFlexGridPagamento.TextMatrix(1, 1) = "" Then
              S_ErroBox "Não foram geradas as parcelas da Fatura. Informe as condições de pagamento", _
                        "Gerar as parcelas", _
                        "Validação de Campo..."
              Exit Sub
        End If
        
        
        If txtIDOrdemServico.Text = "" Then
            S_ErroBox "Para gerar Fatura, a Ordem de Serviço precisa ser gravado antes", _
                      "Ordem de Serviço não gravado.", _
                      "Validação de Campo..."
           Exit Sub
        End If
        

        If txtStatus.Text = "CANCELADO" Then
                MsgBox "Esta Ordem de Serviço teve o contrato Cancelado." & vbCrLf & vbCrLf & "Não pode ser mais alterado.", vbCritical, "Verificação de Dados"
                Exit Sub
        End If
        
        If txtIDCliente.Text = "" Then
            S_ErroBox "Informe um cliente cadastrado para poder gerar a Fatura.", _
                      "Pesquise o Cliente na opção pesquisar.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        DoEvents
        CnnConexao.BeginTrans
        
        'Pega ultima Fatura
        If Len(Trim(txtFatura.Text)) = 0 Then
             Dim rstUltimaFatura As New ADODB.Recordset
             Dim cmdUltimaFatura As New ADODB.Command
             
             Let SqlView = "Select UltimaFatura, UltimaFaturaSemRecolhimento From Vendas_ConfiguracaoFaturamento " & _
                                   "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
        
             Set rstUltimaFatura = CreateObject("ADODB.RecordSet")
             Set rstUltimaFatura.ActiveConnection = CnnConexao
                 rstUltimaFatura.Open SqlView, , adOpenKeyset, adCmdTable
             With rstUltimaFatura
                   If .RecordCount > 0 Then
                      .MoveLast: .MoveFirst
                      axUltimaFatura = Val(!UltimaFatura) + 1
                      axUltimaFatura = F_Zero(Str(axUltimaFatura), 6)
                      !UltimaFatura = axUltimaFatura
                      .Update
                      .Requery
                    
                      If MSHFlexGridPagamento.TextMatrix(1, 1) <> vbNullString Then
                            CnnConexao.Execute "Update Eventos_OrdemServico Set " & _
                                               "NumeroFatura = '" & IIf(IsNull(axUltimaFatura), vbNullString, axUltimaFatura) & "', " & _
                                               "DataFatura = '" & Date & "', " & _
                                               "VencimentoFatura = '" & MSHFlexGridPagamento.TextMatrix(1, 1) & "', " & _
                                               "ObservacaoFatura = '" & IIf(IsNull(txtObservacaoFatura.Text), vbNullString, txtObservacaoFatura.Text) & "', " & _
                                               "ID_SubGrupo = '" & ComboSubGrupo.id & "', " & _
                                               "ID_Banco = '" & ComboBanco.id & "', " & _
                                               "ID_NaturezaOperacao = '" & ComboNaturezaOperacao.id & "', " & _
                                               "Status = 'FATURADA'" & _
                                               "Where ID_OrdemServico = " & txtIDOrdemServico.Text
                      End If

                      Let SqlView = "Select * From Eventos_OrdemServico " & _
                                         "Where Eventos_OrdemServico.FlagExclusao=False  " & _
                                         "order by ID_OrdemServico"
                                         
                      Set rstOrdemServico = CreateObject("ADODB.RecordSet")
                      Set rstOrdemServico.ActiveConnection = CnnConexao
                          rstOrdemServico.Open SqlView, , adOpenKeyset, adCmdTable
                      
                   End If
             End With
             txtFatura.Text = axUltimaFatura
             txtDataFatura.Text = Date
        End If
        
        GerouFatura = True
        'Insere Servicos e Peças no arquivo temporario
        StoCarregaServicosPecas
      
        'Insere no Financeiro
        SIntegrandoAoFinanceiro
        
        CnnConexao.CommitTrans
        
        S_Message "Ativando Impressão de Fatura..."
       On Error GoTo ErrorReport
       
       If rstOrdemServico.RecordCount > 0 Then rstOrdemServico.MoveFirst
          rstOrdemServico.Find "ID_OrdemServico = " & txtIDOrdemServico.Text
       If Not rstOrdemServico.EOF Then
                        Dim CountTable As Long
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing


                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaOrdemServico.rpt")
                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next

                        pCrystalReport.RecordSelectionFormula = "{Eventos_OrdemServico.FlagExclusao}=False " & _
                                                                " and {Eventos_OrdemServico.ID_OrdemServico} = " & txtIDOrdemServico.Text
                                                               
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing

      Else
              S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      rstOrdemServico.Close
      Set rstOrdemServico = Nothing
      Set rstOrdemServico = CreateObject("ADODB.RecordSet")
      Set rstOrdemServico.ActiveConnection = CnnConexao
          rstOrdemServico.Open SqlView, , adOpenKeyset, adCmdTable
               
      mcroundbuttonMenu(13).Enabled = True
      FrameFaturar.Visible = False
      S_EndOFMessage
      Exit Sub
      
SErrorGerarFatura:
         CnnConexao.RollbackTrans
         S_ErroBox "Erro ao gerar a fatura!!!", "Entre em contato com o suporte.", "Gerar Fatura..."
         FrameFaturar.Visible = False
         
ErrorReport:
      S_EndOFMessage
End Sub
Private Sub ReimprimirFatura()
       On Error GoTo SErrorReimprimirFatura
        
        Dim CountGrid As Integer
        Dim GerouFatura As Boolean
        
        If txtIDOrdemServico.Text = "" Then
            S_ErroBox "Para reimprimir a Fatura, a Ordem de Serviço precisa ser gravado antes", _
                      "Ordem de Serviço não gravado.", _
                      "Validação de Campo..."
           Exit Sub
        End If

        If txtStatus.Text = "CANCELADO" Then
                MsgBox "Esta Ordem de Serviço teve o contrato Cancelado." & vbCrLf & vbCrLf & "Não pode ser mais alterado.", vbCritical, "Verificação de Dados"
                Exit Sub
        End If
        
        If txtFatura.Text = "" Then
            S_ErroBox "Essa ordem de Fatura não foi faturada ainda.", _
                      "Utilize a opção Faturar.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        DoEvents
        
        'Insere Servicos e Peças no arquivo temporario
        StoCarregaServicosPecas
              
        S_Message "Ativando Impressão de Fatura..."
       On Error GoTo ErrorReport
       
       If rstOrdemServico.RecordCount > 0 Then rstOrdemServico.MoveFirst
          rstOrdemServico.Find "ID_OrdemServico = " & txtIDOrdemServico.Text
       If Not rstOrdemServico.EOF Then
                        Dim CountTable As Long
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing


                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaOrdemServico.rpt")
                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next

                        pCrystalReport.RecordSelectionFormula = "{Eventos_OrdemServico.FlagExclusao}=False " & _
                                                                " and {Eventos_OrdemServico.ID_OrdemServico} = " & txtIDOrdemServico.Text
                                                               
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing

      Else
              S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      
      mcroundbuttonMenu(13).Enabled = True
      FrameFaturar.Visible = False
      S_EndOFMessage
      Exit Sub
      
SErrorReimprimirFatura:
         S_ErroBox "Erro ao gerar a fatura!!!", "Entre em contato com o suporte.", "Gerar Fatura..."
         FrameFaturar.Visible = False
         
ErrorReport:
      S_EndOFMessage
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
                              Set parInsetFinanceiro = .CreateParameter("parIDEstabelecimento", adInteger, , , txtIDCliente.Text): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDEmpresa", adInteger, , , EmpresaID): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDDocumento", adInteger, , , 9): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDocumento", adChar, , 50, axUltimaFatura): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parNotaFiscal", adChar, , 10, axUltimaFatura): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parTipo", adChar, , 5, "1"): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDSubGrupo", adInteger, , , ComboSubGrupo.id): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parValor", adCurrency, , 12, CDbl(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0))): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDataPrevisao", adDate, , 10, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1)): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDataVencimento", adDate, , 10, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1)): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parDataPagamento", adDate, , 10, Null): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parIDBanco", adInteger, , 12, ComboBanco.id): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parValorPago", adCurrency, , 12, 0): .Parameters.Append parInsetFinanceiro
                              Set parInsetFinanceiro = .CreateParameter("parObjeto", adChar, , 50, Null): .Parameters.Append parInsetFinanceiro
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


Private Sub StoCarregaServicosPecas()

 On Error GoTo ErrorCarregaServicosPecas

        'carregar os Servicos e acessorios num só arquivo
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        
         Rem *** CARREGANDO SERVIÇOS  ***
         Dim rstTempServicos As New ADODB.Recordset
         Dim cmdTempServicos As New ADODB.Command
         
         Set cmdTempServicos.ActiveConnection = CnnConexao
             cmdTempServicos.CommandText = "SP_ReturnOrdemServicoServicos"
         Set rstTempServicos = cmdTempServicos.Execute(, txtIDOrdemServico.Text, adCmdStoredProc)
         With rstTempServicos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                             If !Codigo <> vbNullString Then
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao,  Quantidade, Unitario, Total) " & _
                                                "Values " & _
                                                "(" & EmpresaID & ", " & txtIDOrdemServico.Text & ", '" & !Codigo & "', '" & !Descricao & "',  " & !quantidade & "," & Replace(Replace(!ValorUnitario, ".", ""), ",", ".") & ", " & Replace(Replace(!ValorTotal, ".", ""), ",", ".") & ")"
                             End If
                            .MoveNext
                   Loop
                End If
                .Requery
                .Close
                Set rstTempServicos = Nothing
                Set rstTempServicos = Nothing
         End With
         

         Rem *** CARREGANDO Peças ***
         Dim rstTempPecas As New ADODB.Recordset
         Dim cmdTempPecas As New ADODB.Command
         
         Set cmdTempPecas.ActiveConnection = CnnConexao
             cmdTempPecas.CommandText = "SP_ReturnOrdemServicoPecas"
         Set rstTempPecas = cmdTempPecas.Execute(, txtIDOrdemServico.Text, adCmdStoredProc)
         With rstTempPecas
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Do While Not .EOF
                         If !Codigo <> vbNullString Then
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Quantidade, Unitario, Total) " & _
                                                       "Values " & _
                                                       "(" & EmpresaID & ", " & txtIDOrdemServico.Text & ", '" & !Codigo & "', '" & !Descricao & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!ValorUnitario, ".", ""), ",", ".") & ", " & Replace(Replace(!ValorTotal, ".", ""), ",", ".") & ")"
                         End If
                         .MoveNext
                 Loop
              End If
              .Requery
              .Close
              Set rstTempPecas = Nothing
              Set cmdTempPecas = Nothing
         End With
  

ErrorCarregaServicosPecas:
        S_EndOFMessage

End Sub
