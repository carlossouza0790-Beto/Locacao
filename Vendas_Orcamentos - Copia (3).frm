VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form VendasOrcamentos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Pedidos de Locação / Vendas"
   ClientHeight    =   9000
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   17205
   Icon            =   "Vendas_Orcamentos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9000
   ScaleWidth      =   17205
   Begin VB.TextBox txtOrcamento 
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
      Left            =   3960
      MaxLength       =   20
      TabIndex        =   219
      Top             =   7920
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame FrameCancelamento 
      Height          =   8895
      Left            =   0
      TabIndex        =   0
      Top             =   9000
      Visible         =   0   'False
      Width           =   17175
      Begin VB.PictureBox CommandButtonRodape 
         Height          =   495
         Index           =   2
         Left            =   0
         ScaleHeight     =   435
         ScaleWidth      =   2115
         TabIndex        =   175
         ToolTipText     =   "Números de registro atuais no banco de dados."
         Top             =   12120
         Width           =   2175
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   35
         Left            =   4200
         TabIndex        =   215
         ToolTipText     =   "Cancelar Pedido"
         Top             =   2160
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "Cancelar Pedido"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":0C9A
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   36
         Left            =   7200
         TabIndex        =   216
         ToolTipText     =   "Sair sem Cancelar"
         Top             =   4080
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
         Caption         =   "Sair "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":0E8D
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   34
         Left            =   10080
         TabIndex        =   217
         ToolTipText     =   "Cancelar Fatura"
         Top             =   2160
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
         Caption         =   "Cancelar Fatura"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":1081
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cancelar Fatura ou Pedido"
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
         Height          =   360
         Index           =   22
         Left            =   5400
         TabIndex        =   1
         Top             =   720
         Width           =   6045
      End
   End
   Begin VB.Frame FrameEncerrarContrato 
      Height          =   8775
      Left            =   0
      TabIndex        =   163
      Top             =   9000
      Visible         =   0   'False
      Width           =   17175
      Begin VB.TextBox TxtIDOrdemServico 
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
         Left            =   15000
         MaxLength       =   20
         TabIndex        =   167
         Top             =   240
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.CheckBox chkMarcarEquipamentos 
         Caption         =   "Marcar todos os equipamentos para Manutenção"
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
         Left            =   600
         TabIndex        =   166
         ToolTipText     =   "Marca todos os equipamentos para Manutenção"
         Top             =   6720
         Width           =   5415
      End
      Begin VB.TextBox txtMotivoEncerramento 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   4080
         MaxLength       =   50
         TabIndex        =   165
         Tag             =   "C"
         Top             =   1800
         Width           =   4575
      End
      Begin VB.TextBox TxtContratoEncerrado 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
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
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   4080
         MaxLength       =   15
         TabIndex        =   164
         Tag             =   "C"
         Top             =   840
         Width           =   1935
      End
      Begin rdActiveDate.ActiveDate ActDataEncerramentoContrato 
         Height          =   315
         Left            =   4080
         TabIndex        =   168
         ToolTipText     =   "Data de Inicio do Contrato"
         Top             =   1320
         Width           =   1905
         _ExtentX        =   3360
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridEncerramento 
         Height          =   3615
         Left            =   600
         TabIndex        =   169
         ToolTipText     =   "Clique para marcar os Equipamentos que irão para Manutenção."
         Top             =   2880
         Width           =   15945
         _ExtentX        =   28125
         _ExtentY        =   6376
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
         Index           =   18
         Left            =   12480
         TabIndex        =   205
         ToolTipText     =   "Sair do Encerramento do Contrato"
         Top             =   6600
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
         Caption         =   "Não Encerrar "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":127F
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   19
         Left            =   9600
         TabIndex        =   206
         ToolTipText     =   "Encerrar Contrato"
         Top             =   6600
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "Confirmar Encerramento"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":1466
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   37
         Left            =   6600
         TabIndex        =   207
         ToolTipText     =   "Imprimir OS"
         Top             =   6600
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "      Imprimir OS"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":1645
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Produtos para Manutenção"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   360
         Index           =   23
         Left            =   4920
         TabIndex        =   174
         Top             =   2400
         Width           =   6045
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Motivo Encerramento:"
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
         Left            =   1725
         TabIndex        =   173
         Top             =   1800
         Width           =   2190
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Encerrado em:"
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
         Left            =   2475
         TabIndex        =   172
         Top             =   1320
         Width           =   1440
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Encerrar Contrato"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   720
         Index           =   0
         Left            =   4800
         TabIndex        =   171
         Top             =   240
         Width           =   6045
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contrato:"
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
         Left            =   2955
         TabIndex        =   170
         Top             =   840
         Width           =   960
      End
   End
   Begin VB.Frame FrameCadastroObras 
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
      Height          =   4215
      Left            =   2880
      TabIndex        =   144
      Top             =   8850
      Visible         =   0   'False
      Width           =   10575
      Begin VB.CommandButton butCepObra 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   3000
         Picture         =   "Vendas_Orcamentos.frx":1842
         Style           =   1  'Graphical
         TabIndex        =   178
         Top             =   1200
         Width           =   375
      End
      Begin VB.CheckBox ChkDadosCliente 
         Caption         =   "Dados do Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   8040
         TabIndex        =   152
         Top             =   840
         Width           =   2295
      End
      Begin VB.TextBox txtEstadoObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   2
         TabIndex        =   151
         ToolTipText     =   "Informe o Estado da Obra"
         Top             =   2280
         Width           =   735
      End
      Begin VB.TextBox txtCidadeObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6195
         MaxLength       =   50
         TabIndex        =   150
         ToolTipText     =   "Informe a Cidade da Obra"
         Top             =   2280
         Width           =   2175
      End
      Begin VB.TextBox txtBairroObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   149
         ToolTipText     =   "Informe o Bairro da obra."
         Top             =   2280
         Width           =   2175
      End
      Begin VB.TextBox txtComplementoObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   148
         ToolTipText     =   "Informe o complemento da obra (ex. referência, segundo número, lote, quadra)."
         Top             =   1920
         Width           =   6615
      End
      Begin VB.TextBox txtNroObra 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   10
         TabIndex        =   147
         ToolTipText     =   "Informe o número do endereço da obra."
         Top             =   1560
         Width           =   735
      End
      Begin VB.TextBox txtEnderecoObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   100
         TabIndex        =   146
         ToolTipText     =   "Informe o Endereço da obra."
         Top             =   1560
         Width           =   6615
      End
      Begin VB.TextBox TxtNomeObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   1755
         MaxLength       =   80
         TabIndex        =   145
         Tag             =   "C"
         ToolTipText     =   "Informe o Nome da Obra"
         Top             =   840
         Width           =   5895
      End
      Begin MSMask.MaskEdBox MasCepObra 
         Height          =   300
         Left            =   1755
         TabIndex        =   153
         ToolTipText     =   "Informe o número do CEP da Obra"
         Top             =   1200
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   22
         Left            =   6840
         TabIndex        =   213
         ToolTipText     =   "Sair "
         Top             =   3000
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1296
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
         Picture         =   "Vendas_Orcamentos.frx":353C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   23
         Left            =   4680
         TabIndex        =   214
         ToolTipText     =   "Confirma Cadastro da Obra"
         Top             =   3000
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1296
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
         Picture         =   "Vendas_Orcamentos.frx":372E
         BackColor       =   14215660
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
         Index           =   11
         Left            =   8565
         TabIndex        =   162
         Top             =   2280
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
         Index           =   10
         Left            =   8910
         TabIndex        =   161
         Top             =   1560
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
         Index           =   6
         Left            =   240
         TabIndex        =   160
         Top             =   1920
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
         Index           =   8
         Left            =   5340
         TabIndex        =   159
         Top             =   2280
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
         Index           =   5
         Left            =   1185
         TabIndex        =   158
         Top             =   1200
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
         Index           =   9
         Left            =   1005
         TabIndex        =   157
         Top             =   2280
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
         Index           =   4
         Left            =   645
         TabIndex        =   156
         Top             =   1560
         Width           =   1005
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Cadastro Rápido de Obras"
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
         TabIndex        =   155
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
         Index           =   38
         Left            =   960
         TabIndex        =   154
         Top             =   840
         Width           =   630
      End
   End
   Begin VB.Frame FrameGerarDuplicata 
      Height          =   9015
      Left            =   0
      TabIndex        =   140
      Top             =   9000
      Visible         =   0   'False
      Width           =   17175
      Begin VB.TextBox txtDescricaoFatura 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   1500
         Left            =   3480
         MultiLine       =   -1  'True
         TabIndex        =   141
         Tag             =   "C"
         Top             =   6120
         Width           =   8895
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   31
         Left            =   9480
         TabIndex        =   208
         ToolTipText     =   "Gerar Recibo"
         Top             =   2160
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
         Caption         =   "  Gerar Recibo"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":390D
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   32
         Left            =   3960
         TabIndex        =   209
         ToolTipText     =   "Gerar Fatura "
         Top             =   2160
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "    Gerar Fatura"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":3B00
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   33
         Left            =   6960
         TabIndex        =   210
         ToolTipText     =   "Sair Sem Gerar Fatura"
         Top             =   4680
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
         Caption         =   "Sair "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":3CED
         BackColor       =   14215660
         ForeColor       =   8388608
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
         Left            =   3480
         TabIndex        =   143
         Top             =   5760
         Width           =   6045
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Gerar Fatura"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   840
         Index           =   21
         Left            =   4920
         TabIndex        =   142
         Top             =   720
         Width           =   6045
      End
   End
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
      Height          =   5175
      Left            =   1920
      TabIndex        =   114
      Top             =   8010
      Visible         =   0   'False
      Width           =   12495
      Begin VB.CommandButton butCep 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   3000
         Picture         =   "Vendas_Orcamentos.frx":3EDF
         Style           =   1  'Graphical
         TabIndex        =   177
         Top             =   1560
         Width           =   375
      End
      Begin VB.TextBox txtTelefoneCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   20
         TabIndex        =   125
         ToolTipText     =   "Informe Telefone do Cliente"
         Top             =   3000
         Width           =   3135
      End
      Begin VB.TextBox txtCelularCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   5955
         MaxLength       =   20
         TabIndex        =   124
         ToolTipText     =   "Informe Celular do Cliente"
         Top             =   3000
         Width           =   2415
      End
      Begin VB.TextBox txtCnpjCliente 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   20
         TabIndex        =   123
         ToolTipText     =   "Informe CPF/CNPJ do Cliente"
         Top             =   840
         Width           =   2055
      End
      Begin VB.TextBox txtInscricaoEstadualCliente 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6480
         MaxLength       =   20
         TabIndex        =   122
         ToolTipText     =   "Informe RG/IE do Cliente"
         Top             =   840
         Width           =   1935
      End
      Begin VB.TextBox txtNomeCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   1755
         MaxLength       =   80
         TabIndex        =   121
         Tag             =   "C"
         ToolTipText     =   "Informe o Nome do Cliente"
         Top             =   1200
         Width           =   6615
      End
      Begin VB.TextBox txtEnderecoCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   100
         TabIndex        =   120
         ToolTipText     =   "Informe o Endereço do Cliente"
         Top             =   1920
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
         TabIndex        =   119
         ToolTipText     =   "Informe o número do endereço do Cliente"
         Top             =   1920
         Width           =   735
      End
      Begin VB.TextBox txtComplementoCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   118
         ToolTipText     =   "Informe o complemento do Cliente (ex. referência, segundo número, lote, quadra)."
         Top             =   2280
         Width           =   6615
      End
      Begin VB.TextBox txtBairroCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   117
         ToolTipText     =   "Informe o Bairro do Cliente"
         Top             =   2640
         Width           =   3135
      End
      Begin VB.TextBox txtCidadeCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   5955
         MaxLength       =   50
         TabIndex        =   116
         ToolTipText     =   "Informe a Cidade do Cliente"
         Top             =   2640
         Width           =   2415
      End
      Begin VB.TextBox txtEstadoCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   2
         TabIndex        =   115
         ToolTipText     =   "Informe o Estado do Cliente"
         Top             =   2640
         Width           =   735
      End
      Begin MSMask.MaskEdBox MaskCepCliente 
         Height          =   300
         Left            =   1755
         TabIndex        =   126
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   24
         Left            =   8040
         TabIndex        =   211
         ToolTipText     =   "Sair do Cadastro Rapido de Cliente"
         Top             =   3600
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1508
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
         Picture         =   "Vendas_Orcamentos.frx":5BD9
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   25
         Left            =   5880
         TabIndex        =   212
         ToolTipText     =   "Gravar Cliente"
         Top             =   3600
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1508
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
         Picture         =   "Vendas_Orcamentos.frx":5DCB
         BackColor       =   14215660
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
         TabIndex        =   139
         Top             =   3000
         Width           =   945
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
         Left            =   5160
         TabIndex        =   138
         Top             =   3000
         Width           =   750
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
         TabIndex        =   137
         Top             =   840
         Width           =   1170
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
         TabIndex        =   136
         Top             =   840
         Width           =   705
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
         TabIndex        =   135
         Top             =   1200
         Width           =   630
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
         TabIndex        =   134
         Top             =   240
         Width           =   3975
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
         TabIndex        =   133
         Top             =   1920
         Width           =   1005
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
         TabIndex        =   132
         Top             =   2640
         Width           =   645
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
         TabIndex        =   131
         Top             =   1560
         Width           =   465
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
         Left            =   5100
         TabIndex        =   130
         Top             =   2640
         Width           =   750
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
         TabIndex        =   129
         Top             =   2280
         Width           =   1410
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
         TabIndex        =   128
         Top             =   1920
         Width           =   420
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
         TabIndex        =   127
         Top             =   2640
         Width           =   765
      End
   End
   Begin VB.TextBox txtAutoEquipamento 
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
      Left            =   3000
      MaxLength       =   20
      TabIndex        =   70
      Top             =   7920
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
      Left            =   120
      MaxLength       =   20
      TabIndex        =   69
      Top             =   7920
      Visible         =   0   'False
      Width           =   975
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
      Left            =   1080
      MaxLength       =   20
      TabIndex        =   68
      Top             =   7920
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   8055
      Left            =   13080
      TabIndex        =   47
      Top             =   0
      Width           =   2415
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
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   49
         ToolTipText     =   "Nome do usuário "
         Top             =   2400
         Width           =   2055
      End
      Begin VB.TextBox vrtSituacao 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H00404040&
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   48
         ToolTipText     =   "Situação do Pedido"
         Top             =   240
         Width           =   2055
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridUltimosOrcamentos 
         Height          =   2145
         Left            =   0
         TabIndex        =   50
         Top             =   3000
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   3784
         _Version        =   393216
         ForeColorSel    =   65535
         Appearance      =   0
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Label LblEncerradoPor 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Encerrado Por"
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
         Height          =   195
         Left            =   120
         TabIndex        =   176
         ToolTipText     =   "Data atual do orçamento."
         Top             =   960
         Visible         =   0   'False
         Width           =   2070
      End
      Begin VB.Label LblEncerrado 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Encerrado em:"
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
         Left            =   330
         TabIndex        =   67
         Top             =   510
         Visible         =   0   'False
         Width           =   1545
      End
      Begin VB.Label LblDataEncerrado 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Data Encerramento"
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
         Height          =   195
         Left            =   120
         TabIndex        =   66
         ToolTipText     =   "Data atual do orçamento."
         Top             =   720
         Visible         =   0   'False
         Width           =   2070
      End
      Begin VB.Label LabelTotalFreteSeguro 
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
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   120
         TabIndex        =   65
         Top             =   6720
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Desloc./Seguro"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   26
         Left            =   120
         TabIndex        =   64
         Top             =   6480
         Width           =   1935
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Últimos Pedidos"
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
         Index           =   15
         Left            =   255
         TabIndex        =   63
         Top             =   2760
         Width           =   1710
      End
      Begin VB.Line Line2 
         BorderWidth     =   2
         X1              =   0
         X2              =   2400
         Y1              =   5280
         Y2              =   5280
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
         Index           =   13
         Left            =   600
         TabIndex        =   62
         Top             =   2160
         Width           =   1185
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Pedido Nº:"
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
         Index           =   1
         Left            =   120
         TabIndex        =   61
         Top             =   1215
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
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   120
         TabIndex        =   60
         ToolTipText     =   "Número do Orçamento."
         Top             =   1440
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
         TabIndex        =   59
         ToolTipText     =   "Data atual do orçamento."
         Top             =   1820
         Width           =   2070
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Equipamentos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   6
         Left            =   120
         TabIndex        =   58
         Top             =   5400
         Width           =   1875
      End
      Begin VB.Label LabelTotalEquipamento 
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
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   120
         TabIndex        =   57
         Top             =   5640
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Acessórios:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   9
         Left            =   120
         TabIndex        =   56
         Top             =   6000
         Width           =   1590
      End
      Begin VB.Label LabelTotalAcessorio 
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
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   120
         TabIndex        =   55
         Top             =   6170
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Pedido:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   10
         Left            =   120
         TabIndex        =   54
         Top             =   7515
         Width           =   1230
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
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   120
         TabIndex        =   53
         Top             =   7680
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Desconto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   36
         Left            =   120
         TabIndex        =   52
         Top             =   6960
         Width           =   1395
      End
      Begin VB.Label LabelTotalDesconto 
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
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   120
         TabIndex        =   51
         Top             =   7200
         Width           =   2010
      End
   End
   Begin VB.Frame FrameOrcamento 
      Height          =   3135
      Index           =   0
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   12975
      Begin VB.TextBox txtCarregarOrcamento 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   8760
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   218
         Top             =   240
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   8280
         Picture         =   "Vendas_Orcamentos.frx":5FAA
         Style           =   1  'Graphical
         TabIndex        =   179
         ToolTipText     =   "Pesquisa de Clientes"
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   8280
         Picture         =   "Vendas_Orcamentos.frx":837C
         Style           =   1  'Graphical
         TabIndex        =   25
         ToolTipText     =   "Carrega todas as Obras"
         Top             =   1320
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtNumero 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8400
         MaxLength       =   15
         TabIndex        =   24
         Tag             =   "C"
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox txtSubLocação 
         BackColor       =   &H00FFFFFF&
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1080
         MaxLength       =   80
         TabIndex        =   23
         ToolTipText     =   "De qual empresa o equipamento foi sublocado"
         Top             =   2760
         Width           =   7335
      End
      Begin VB.TextBox txtSubContrato 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   300
         Left            =   11880
         MaxLength       =   20
         TabIndex        =   22
         ToolTipText     =   "Versão do Contrato"
         Top             =   2040
         Width           =   375
      End
      Begin VB.TextBox txtObservação 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1080
         MaxLength       =   255
         TabIndex        =   21
         ToolTipText     =   "Observação"
         Top             =   2400
         Width           =   11655
      End
      Begin VB.TextBox txtVencimentoLocacao 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   8280
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   20
         ToolTipText     =   "Vencimento da Locação"
         Top             =   2040
         Width           =   1095
      End
      Begin VB.TextBox txtDiasContrato 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   5760
         MaxLength       =   20
         TabIndex        =   19
         ToolTipText     =   "Dias para"
         Top             =   2040
         Width           =   735
      End
      Begin VB.TextBox txtContrato 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   300
         Left            =   10800
         MaxLength       =   20
         TabIndex        =   18
         ToolTipText     =   "Numero do Contrato"
         Top             =   2040
         Width           =   975
      End
      Begin VB.TextBox txtEstado 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8400
         MaxLength       =   2
         TabIndex        =   17
         Tag             =   "C"
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox txtCidade 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   4440
         MaxLength       =   50
         TabIndex        =   16
         Tag             =   "C"
         Top             =   960
         Width           =   3375
      End
      Begin VB.TextBox txtEndereço 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1080
         MaxLength       =   50
         TabIndex        =   15
         Tag             =   "C"
         Top             =   600
         Width           =   6735
      End
      Begin VB.TextBox txtBairro 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1080
         MaxLength       =   50
         TabIndex        =   14
         Tag             =   "C"
         Top             =   960
         Width           =   2415
      End
      Begin VB.Frame FrameFatura 
         Caption         =   "Fatura"
         ForeColor       =   &H00808080&
         Height          =   855
         Left            =   9720
         TabIndex        =   10
         Top             =   1035
         Width           =   3015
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
            TabIndex        =   12
            ToolTipText     =   "Numero da Fatura"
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
            Left            =   1800
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   11
            ToolTipText     =   "Data da Fatura"
            Top             =   360
            Width           =   1095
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
            Index           =   14
            Left            =   1200
            TabIndex        =   13
            Top             =   360
            Width           =   480
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Nota Fiscal"
         ForeColor       =   &H00808080&
         Height          =   855
         Left            =   9720
         TabIndex        =   6
         Top             =   120
         Width           =   3015
         Begin VB.TextBox txtDataNotaFiscal 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1800
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   8
            ToolTipText     =   "Data da Nota Fiscal"
            Top             =   360
            Width           =   1095
         End
         Begin VB.TextBox txtNotaFiscal 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   7
            ToolTipText     =   "Nota Fiscal"
            Top             =   360
            Width           =   975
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
            Index           =   5
            Left            =   1200
            TabIndex        =   9
            Top             =   360
            Width           =   480
         End
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   3
         Left            =   7845
         Picture         =   "Vendas_Orcamentos.frx":A74E
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Cadastro Rápido de Obras"
         Top             =   1320
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   2
         Left            =   7845
         Picture         =   "Vendas_Orcamentos.frx":CB20
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Cadastro Rápido de Clientes"
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox txtValorDesconto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   11640
         MaxLength       =   20
         TabIndex        =   3
         ToolTipText     =   "Desconto Geral"
         Top             =   2760
         Width           =   1095
      End
      Begin SimpleCombo.Combo comboCliente 
         Height          =   315
         Left            =   1080
         TabIndex        =   26
         ToolTipText     =   "Informe o cliente que deseja Orçar."
         Top             =   240
         Width           =   6765
         _ExtentX        =   11933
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
      Begin SimpleCombo.Combo comboObra 
         Height          =   315
         Left            =   1080
         TabIndex        =   27
         ToolTipText     =   "Informe  a Obra do cliente."
         Top             =   1320
         Width           =   6765
         _ExtentX        =   11933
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
      Begin SimpleCombo.Combo ComboVendedor 
         Height          =   315
         Left            =   1080
         TabIndex        =   28
         Top             =   1680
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
      Begin rdActiveDate.ActiveDate actDataInicioContrato 
         Height          =   315
         Left            =   1080
         TabIndex        =   29
         ToolTipText     =   "Data de Inicio do Contrato"
         Top             =   2040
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
      Begin MSMask.MaskEdBox MaskHorario 
         Height          =   300
         Left            =   3960
         TabIndex        =   30
         Tag             =   "C"
         ToolTipText     =   "Informe a Hora Inicial do serviço executado"
         Top             =   2040
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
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
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº:"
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
         Left            =   8040
         TabIndex        =   46
         Top             =   600
         Width           =   330
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SubLocação:"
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
         Height          =   195
         Index           =   27
         Left            =   30
         TabIndex        =   45
         Top             =   2760
         Width           =   1095
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Obs.:"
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
         Left            =   525
         TabIndex        =   44
         Top             =   2400
         Width           =   540
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Vcto. Locação:"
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
         Left            =   6720
         TabIndex        =   43
         Top             =   2040
         Width           =   1530
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Dias:"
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
         Left            =   5160
         TabIndex        =   42
         Top             =   2040
         Width           =   495
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Inicio:"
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
         Left            =   480
         TabIndex        =   41
         Top             =   2040
         Width           =   615
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "UF:"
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
         Left            =   8040
         TabIndex        =   40
         Top             =   960
         Width           =   345
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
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
         Index           =   18
         Left            =   3600
         TabIndex        =   39
         Top             =   960
         Width           =   750
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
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
         Index           =   4
         Left            =   405
         TabIndex        =   38
         Top             =   960
         Width           =   645
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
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
         Index           =   0
         Left            =   60
         TabIndex        =   37
         Top             =   600
         Width           =   1005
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
         Left            =   45
         TabIndex        =   36
         Top             =   1680
         Width           =   1020
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contrato:"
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
         Left            =   9795
         TabIndex        =   35
         Top             =   2040
         Width           =   960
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
         Index           =   3
         Left            =   495
         TabIndex        =   34
         Top             =   1320
         Width           =   555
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
         Left            =   330
         TabIndex        =   33
         Top             =   240
         Width           =   765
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
         Index           =   35
         Left            =   10575
         TabIndex        =   32
         Top             =   2760
         Width           =   1020
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Horário:"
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
         Left            =   3120
         TabIndex        =   31
         Top             =   2040
         Width           =   780
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4815
      Left            =   0
      TabIndex        =   71
      Top             =   3240
      Width           =   13005
      _ExtentX        =   22939
      _ExtentY        =   8493
      _Version        =   393216
      Tab             =   1
      TabHeight       =   520
      BackColor       =   -2147483634
      ForeColor       =   8421504
      TabCaption(0)   =   "Equipamentos"
      TabPicture(0)   =   "Vendas_Orcamentos.frx":EEF2
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "FrameDevolvido"
      Tab(0).Control(1)=   "ComboPatrimonios"
      Tab(0).Control(2)=   "MSHFlexGridOrcamento"
      Tab(0).Control(3)=   "MSHFlexGridAcessorios"
      Tab(0).Control(4)=   "LabelOrcamento(0)"
      Tab(0).Control(5)=   "LabelOrcamento(7)"
      Tab(0).ControlCount=   6
      TabCaption(1)   =   "Fatura"
      TabPicture(1)   =   "Vendas_Orcamentos.frx":EF0E
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "LabelOrcamento(16)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "LabelOrcamento(20)"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "LabelEstoque(7)"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "LabelEstoque(4)"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "LabelEstoque(8)"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "LabelOrcamento(38)"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "LabelOrcamento(39)"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "LlbDiaFaturamento"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "mcroundbuttonMenu(26)"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "mcroundbuttonMenu(14)"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "mcroundbuttonMenu(13)"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "ComboFormaPagamento"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "ComboBanco"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).Control(13)=   "ComboNaturezaOperacao"
      Tab(1).Control(13).Enabled=   0   'False
      Tab(1).Control(14)=   "ComboSubGrupo"
      Tab(1).Control(14).Enabled=   0   'False
      Tab(1).Control(15)=   "MSHFlexGridPagamento"
      Tab(1).Control(15).Enabled=   0   'False
      Tab(1).Control(16)=   "txtCondicoesPagamento"
      Tab(1).Control(16).Enabled=   0   'False
      Tab(1).Control(17)=   "FrameNossoNumero"
      Tab(1).Control(17).Enabled=   0   'False
      Tab(1).ControlCount=   18
      TabCaption(2)   =   "Frete Obra"
      TabPicture(2)   =   "Vendas_Orcamentos.frx":EF2A
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame4"
      Tab(2).ControlCount=   1
      Begin VB.Frame FrameNossoNumero 
         Caption         =   "Boleto"
         ForeColor       =   &H00808080&
         Height          =   855
         Left            =   9480
         TabIndex        =   222
         Top             =   2640
         Width           =   3015
         Begin VB.TextBox txtNossoNumero 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   223
            ToolTipText     =   "Numero da Fatura"
            Top             =   360
            Width           =   2775
         End
      End
      Begin VB.Frame FrameDevolvido 
         Caption         =   "Devolvido"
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
         Height          =   1815
         Left            =   -66480
         TabIndex        =   96
         Top             =   720
         Visible         =   0   'False
         Width           =   4335
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridDevolvido 
            Height          =   1455
            Left            =   120
            TabIndex        =   97
            ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
            Top             =   240
            Width           =   4140
            _ExtentX        =   7303
            _ExtentY        =   2566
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
      End
      Begin VB.TextBox txtCondicoesPagamento 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   5280
         MaxLength       =   20
         TabIndex        =   95
         ToolTipText     =   "Condições de Pagamento"
         Top             =   600
         Width           =   3255
      End
      Begin VB.Frame Frame4 
         Height          =   4215
         Left            =   -74880
         TabIndex        =   72
         Top             =   360
         Width           =   12735
         Begin VB.TextBox txtPedidoCliente 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   9000
            MaxLength       =   30
            TabIndex        =   84
            ToolTipText     =   "Numero do Pedido do Cliente"
            Top             =   1320
            Width           =   1425
         End
         Begin VB.TextBox txtValorSeguro 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   5400
            MaxLength       =   20
            TabIndex        =   83
            ToolTipText     =   "Valor do Seguro"
            Top             =   1320
            Width           =   1665
         End
         Begin VB.TextBox txtComprador 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1920
            MaxLength       =   80
            TabIndex        =   82
            ToolTipText     =   "Comprador"
            Top             =   1680
            Width           =   8505
         End
         Begin VB.Frame Frame6 
            Caption         =   "Seguro"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   615
            Left            =   6000
            TabIndex        =   79
            Top             =   240
            Visible         =   0   'False
            Width           =   3135
            Begin VB.OptionButton OptSeguro 
               Caption         =   "Sim"
               ForeColor       =   &H80000001&
               Height          =   255
               Index           =   1
               Left            =   2160
               TabIndex        =   81
               Top             =   240
               Width           =   615
            End
            Begin VB.OptionButton OptSeguro 
               Caption         =   "Não"
               ForeColor       =   &H00808080&
               Height          =   315
               Index           =   0
               Left            =   1320
               TabIndex        =   80
               Top             =   220
               Value           =   -1  'True
               Width           =   1215
            End
         End
         Begin VB.Frame Frame5 
            Caption         =   "Frete Por Conta"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   615
            Left            =   9360
            TabIndex        =   76
            Top             =   240
            Visible         =   0   'False
            Width           =   3135
            Begin VB.OptionButton OptFrete 
               Caption         =   "Destinatário"
               ForeColor       =   &H00808080&
               Height          =   315
               Index           =   0
               Left            =   120
               TabIndex        =   78
               Top             =   240
               Value           =   -1  'True
               Width           =   1215
            End
            Begin VB.OptionButton OptFrete 
               Caption         =   "Emitente"
               ForeColor       =   &H00808080&
               Height          =   255
               Index           =   1
               Left            =   1920
               TabIndex        =   77
               Top             =   240
               Width           =   1095
            End
         End
         Begin VB.TextBox txtLocalEntrega 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1920
            MaxLength       =   100
            TabIndex        =   75
            ToolTipText     =   "Local de Entrega"
            Top             =   2040
            Width           =   8505
         End
         Begin VB.TextBox txtObservacaoFatura 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   1020
            Left            =   1920
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   74
            ToolTipText     =   "Observação Fatura"
            Top             =   2400
            Width           =   8505
         End
         Begin VB.TextBox txtValorFrete 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1920
            MaxLength       =   20
            TabIndex        =   73
            ToolTipText     =   "Valor do Frete"
            Top             =   1320
            Width           =   1665
         End
         Begin rdActiveDate.ActiveDate ActDataEntrega 
            Height          =   315
            Left            =   1920
            TabIndex        =   85
            ToolTipText     =   "Data de Entrega"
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
            Text            =   " "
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
         Begin SimpleCombo.Combo ComboTransportadora 
            Height          =   315
            Left            =   1920
            TabIndex        =   86
            ToolTipText     =   "Transportadora"
            Top             =   960
            Width           =   4215
            _ExtentX        =   7435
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
            Caption         =   "Pedido Cliente:"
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
            Left            =   7440
            TabIndex        =   94
            Top             =   1320
            Width           =   1485
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Seguro:"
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
            Left            =   3960
            TabIndex        =   93
            Top             =   1320
            Width           =   1350
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Comprador:"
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
            Left            =   690
            TabIndex        =   92
            Top             =   1680
            Width           =   1140
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Local de Entrega:"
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
            Left            =   75
            TabIndex        =   91
            Top             =   2040
            Width           =   1755
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Obs. Fatura:"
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
            Left            =   570
            TabIndex        =   90
            Top             =   2400
            Width           =   1260
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Vr. Deslocamento:"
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
            Left            =   45
            TabIndex        =   89
            Top             =   1320
            Width           =   1830
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Transportadora:"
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
            Left            =   225
            TabIndex        =   88
            Top             =   960
            Width           =   1605
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Data de Entrega:"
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
            Left            =   120
            TabIndex        =   87
            Top             =   600
            Width           =   1710
         End
      End
      Begin SimpleCombo.Combo ComboPatrimonios 
         Height          =   315
         Left            =   -74880
         TabIndex        =   98
         ToolTipText     =   "Escolha um patrimonio disponivel."
         Top             =   1320
         Visible         =   0   'False
         Width           =   2325
         _ExtentX        =   4101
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
         Left            =   -74880
         TabIndex        =   99
         ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
         Top             =   720
         Width           =   12780
         _ExtentX        =   22543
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridAcessorios 
         Height          =   1455
         Left            =   -74880
         TabIndex        =   100
         ToolTipText     =   "Grade de Acessórios. Clique duas vezes para excluir."
         Top             =   3240
         Width           =   12780
         _ExtentX        =   22543
         _ExtentY        =   2566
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPagamento 
         Height          =   1335
         Left            =   4080
         TabIndex        =   101
         ToolTipText     =   "Dados da Fatura - Vencimento, Valor"
         Top             =   2520
         Width           =   4500
         _ExtentX        =   7938
         _ExtentY        =   2355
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
      Begin SimpleCombo.Combo ComboSubGrupo 
         Height          =   315
         Left            =   5280
         TabIndex        =   102
         ToolTipText     =   "SubGrupo Financeiro"
         Top             =   1320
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
         Left            =   5280
         TabIndex        =   103
         ToolTipText     =   "Natureza de Operação"
         Top             =   2040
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
         Left            =   5280
         TabIndex        =   104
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
      Begin SimpleCombo.Combo ComboFormaPagamento 
         Height          =   315
         Left            =   5280
         TabIndex        =   180
         ToolTipText     =   "SubGrupo Financeiro"
         Top             =   960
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   13
         Left            =   2760
         TabIndex        =   202
         ToolTipText     =   "Imprime a Fatura"
         Top             =   3960
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1296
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
         Picture         =   "Vendas_Orcamentos.frx":EF46
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   14
         Left            =   5640
         TabIndex        =   203
         ToolTipText     =   "Consulta a Fatura"
         Top             =   3960
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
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
         Picture         =   "Vendas_Orcamentos.frx":F12F
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   26
         Left            =   8520
         TabIndex        =   204
         ToolTipText     =   "Gerar Boleto"
         Top             =   3960
         Visible         =   0   'False
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1296
         Caption         =   "Gerar Boleto"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":F335
         BackColor       =   14215660
      End
      Begin VB.Label LlbDiaFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         Left            =   11520
         TabIndex        =   221
         Top             =   960
         Width           =   795
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Melhor dia p/ Faturamento:"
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
         Index           =   39
         Left            =   8760
         TabIndex        =   220
         Top             =   960
         Width           =   2715
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         Index           =   38
         Left            =   3075
         TabIndex        =   182
         Top             =   960
         Width           =   2175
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
         Left            =   4560
         TabIndex        =   111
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
         Left            =   3720
         TabIndex        =   110
         Top             =   2040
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
         Left            =   3030
         TabIndex        =   109
         Top             =   1320
         Width           =   2220
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ex.: 15/28/35"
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
         Index           =   20
         Left            =   8760
         TabIndex        =   108
         Top             =   600
         Width           =   1560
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
         Left            =   2670
         TabIndex        =   107
         Top             =   600
         Width           =   2580
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Equipamentos"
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
         Height          =   435
         Index           =   0
         Left            =   -74400
         TabIndex        =   106
         Top             =   360
         Width           =   11400
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Acessórios"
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
         Height          =   435
         Index           =   7
         Left            =   -74280
         TabIndex        =   105
         Top             =   2880
         Width           =   11400
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   15240
      TabIndex        =   197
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
      Picture         =   "Vendas_Orcamentos.frx":F4E7
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   15
      Left            =   0
      TabIndex        =   198
      ToolTipText     =   "Temo de Entrega"
      Top             =   8280
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   1085
      Caption         =   "Termo Entrega"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Vendas_Orcamentos.frx":F6D0
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   16
      Left            =   1920
      TabIndex        =   199
      ToolTipText     =   "Temo de Retira"
      Top             =   8280
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   1085
      Caption         =   "Termo Retira"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Vendas_Orcamentos.frx":F8D9
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   11
      Left            =   3840
      TabIndex        =   200
      ToolTipText     =   "r"
      Top             =   8280
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   1085
      Caption         =   "Contrato"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Vendas_Orcamentos.frx":FAEB
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   27
      Left            =   5760
      TabIndex        =   201
      ToolTipText     =   "Imprime Contrato"
      Top             =   8280
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   1085
      Caption         =   "Comprovante"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Vendas_Orcamentos.frx":FCD8
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7815
      Left            =   15600
      ScaleHeight     =   7815
      ScaleWidth      =   1455
      TabIndex        =   183
      Top             =   0
      Width           =   1455
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   960
         TabIndex        =   184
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
         Picture         =   "Vendas_Orcamentos.frx":FF09
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   960
         TabIndex        =   185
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
         Picture         =   "Vendas_Orcamentos.frx":100E1
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   186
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
         Picture         =   "Vendas_Orcamentos.frx":102EA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   187
         ToolTipText     =   "Pesquisa Pedidos"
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
         Picture         =   "Vendas_Orcamentos.frx":104E7
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   188
         ToolTipText     =   "Cancelar o Pedido"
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
         Picture         =   "Vendas_Orcamentos.frx":106F0
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   189
         ToolTipText     =   "Gravar ou Alterar um Pedido"
         Top             =   3360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Salvar    "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":108D7
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   190
         ToolTipText     =   "Limpar os campos para uma  nova  Ordem de Serviço."
         Top             =   4800
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Novo     "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":10A62
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   191
         ToolTipText     =   "Sair do Pedido"
         Top             =   6960
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Sair         "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":10C47
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   192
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
         Picture         =   "Vendas_Orcamentos.frx":10E3B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   193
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
         Picture         =   "Vendas_Orcamentos.frx":11047
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   10
         Left            =   0
         TabIndex        =   194
         ToolTipText     =   "Renovar o Contrato"
         Top             =   4080
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Renovar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":11221
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   17
         Left            =   0
         TabIndex        =   195
         ToolTipText     =   "Encerrar o Contrato"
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
         Picture         =   "Vendas_Orcamentos.frx":1140A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   12
         Left            =   0
         TabIndex        =   196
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
         Picture         =   "Vendas_Orcamentos.frx":11609
         BackColor       =   14215660
      End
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
      Index           =   37
      Left            =   0
      TabIndex        =   181
      Top             =   0
      Width           =   2580
   End
   Begin VB.Label lblCorDevolvida 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   8160
      TabIndex        =   113
      Top             =   8280
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label LblEquipamentosDevolvidos 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Equipamentos Devolvidos"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   435
      Left            =   8400
      TabIndex        =   112
      Top             =   8280
      Visible         =   0   'False
      Width           =   2895
   End
End
Attribute VB_Name = "VendasOrcamentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Dim rstOrcamento As New ADODB.Recordset
Dim rstOrcamentoEquipamento As New ADODB.Recordset
Dim rstOrcamentoAcessorios As New ADODB.Recordset
Dim rstOrdemServico As New ADODB.Recordset
Dim rstContratoEncerrado As New ADODB.Recordset
Dim rstPatrimonio As New ADODB.Recordset
Dim cmdPatrimonio As New ADODB.Command
Dim rstCarregaPatrimonio As New ADODB.Recordset
Dim cmdCarregaPatrimonio As New ADODB.Command
Dim rstAtualizaPatrimonio As New ADODB.Recordset
Dim cmdAtualizaPatrimonio As New ADODB.Command
Dim rstContratosLancados As New ADODB.Recordset
Dim cmdContratosLancados As New ADODB.Command
Dim cmdVerificaObraZero As New ADODB.Command
Dim rstVerificaObraZero As New ADODB.Recordset
Dim cmdVerificaClienteZero As New ADODB.Command
Dim rstVerificaClienteZero As New ADODB.Recordset
Dim rstEquipamento As New ADODB.Recordset
Dim cmdEquipamento As New ADODB.Command
Dim sqlOrcamento As String

Dim quantidade As Double
Dim IDOrcamento As Long
Dim IDObra As Long
Dim FlagEquipamentoValor As Boolean
Dim FlagAcessorio As Boolean
Dim CountLine As Long
Dim CountForItens As Integer
Dim axUltimaFatura As Long
Dim GerouFatura As Boolean
Dim aDiaFatura() As Integer
Dim LiUltimosOrcamentosID  As ListItem
Dim WhereIm As Boolean
Dim WhereAcessorios As Boolean
Dim axControlarEstoque As Boolean
Dim CountDetalhes As Integer
Dim ValorAtual As Double
Dim TipoFaturaFinanceiro As String
Dim TipoGerarFatura As String
Dim FaturaCancelada As String
Dim DataFaturaCancelada As String
Dim FaturaUnificada As Boolean
Dim IDFaturaUnificada As Long
Dim IDFaturaUnificadaCancelada As Long
Dim ADataE As Date
Dim QtdeEquipamento As Integer
Dim FlagDescricaoUnica As Boolean
Dim IDCliente As Long
Dim TotalReposicao As Double
Dim TotalSubLocado As Currency
Dim FlagClienteBloqueado As Boolean
Dim SituacaoAnterior As String
'Boletos
Dim IDIntegracao As String
Dim NossoNumero As String
Dim ErroBoleto As String
Dim GerouBoleto As Boolean
Dim BoletoRegistrado As String
Dim FlagFaltamDadosBoleto As Boolean

Private Sub ExportarPedidos()
    On Error GoTo ErrorExport
    
    Dim Obj As MSXML2.XMLHTTP60
    Set Obj = New MSXML2.XMLHTTP60
    Dim url, response, Exportar As String
    Dim contentType As String
    Dim resposta As String
    Dim Retorno As Boolean
    Dim axHorario As String
    If MaskHorario.Text = "__:__" Then
         axHorario = ""
    Else
         axHorario = MaskHorario.Text
    End If

    Exportar = Exportar & LabelCodigo.Caption & ";"
    Exportar = Exportar & EmpresaID & ";"
    Exportar = Exportar & ComboCliente.id & ";"
    Exportar = Exportar & comboObra.id & ";"
    Exportar = Exportar & vrtSituacao.Text & ";"
    Exportar = Exportar & actDataInicioContrato.Text & ";"
    Exportar = Exportar & axHorario & ";"
    Exportar = Exportar & txtDiasContrato.Text & ";"
    Exportar = Exportar & txtVencimentoLocacao.Text & ";"
    Exportar = Exportar & txtContrato.Text & ";"
    Exportar = Exportar & txtSubContrato.Text & ";"
    Exportar = Exportar & AjustaNum(LabelTotalEquipamento.Caption, 2) & ";"
    Exportar = Exportar & AjustaNum(LabelTotalAcessorio.Caption, 2) & ";"
    Exportar = Exportar & AjustaNum(LabelTotalDesconto.Caption, 2) & ";"
    Exportar = Exportar & AjustaNum(LabelTotalFreteSeguro.Caption, 2) & ";"
    Exportar = Exportar & AjustaNum(LabelTotalOrcamento.Caption, 2) & ";"
    Exportar = Exportar & actDataInicioContrato.Text & ";"
    Exportar = Exportar & IIf(txtFatura.Text = "", 0, 1) & ";"
    Exportar = Exportar & txtDataFatura.Text & ";"
    Exportar = Exportar & txtObservacaoFatura.Text & ";"
    Exportar = Exportar & 1
    
    url = UrlMobile & "table=tab_pedido&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&pedido[]="
    url = url & Exportar
    contentType = "text/plain;charset=utf-8"
    Obj.Open "GET", url
    Obj.setRequestHeader "Content-Type", contentType
    Obj.send
    resposta = Obj.responseText
    'MsgBox resposta
    S_RegistraLogErros 0, "Exportando Pedido", resposta
    Exportar = vbNullString
    
    Dim rstEquipamentosExportar As New ADODB.Recordset
    Dim cmdEquipamentosExportar As New ADODB.Command
         
    Set cmdEquipamentosExportar.ActiveConnection = CnnConexao
        cmdEquipamentosExportar.CommandText = "SPVendas_ReturnEquipamentos"
    Set rstEquipamentosExportar = cmdEquipamentosExportar.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
    With rstEquipamentosExportar
         If .RecordCount > 0 Then
            .MoveLast: .MoveFirst
            Do While Not .EOF
                     If !ID_Equipamento > 0 Then
                            Exportar = Exportar & EmpresaID & ";"
                            Exportar = Exportar & LabelCodigo.Caption & ";"
                            Exportar = Exportar & !Codigo & ";"
                            Exportar = Exportar & !Descricao & ";"
                            Exportar = Exportar & !PATRIMONIO & ";"
                            Exportar = Exportar & !UnidadeMedida & ";"
                            Exportar = Exportar & AjustaNum(!quantidade, 2) & ";"
                            Exportar = Exportar & AjustaNum(!Valor, 2) & ";"
                            Exportar = Exportar & AjustaNum(!Total, 2) & ";"
                            Exportar = Exportar & AjustaNum(!Preco, 2) & ";"
                            Exportar = Exportar & ";;;"
                            
                            
                       End If
                       .MoveNext
                       If Not .EOF Then Exportar = Exportar & "&pedido_itens[]="
                   Loop
                End If
                .Close
                Set rstEquipamentosExportar = Nothing
                Set cmdEquipamentosExportar = Nothing
    End With
    
    Dim rstAcessoriosExportar As New ADODB.Recordset
    Dim cmdAcessoriosExportar As New ADODB.Command
         
    Set cmdAcessoriosExportar.ActiveConnection = CnnConexao
        cmdAcessoriosExportar.CommandText = "SPVendas_ReturnPedidosAcessorios"
    Set rstAcessoriosExportar = cmdAcessoriosExportar.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
    With rstAcessoriosExportar
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Exportar = Exportar & "&pedido_itens[]="
                 Do While Not .EOF
                          If Not IsNull(!ID_Acessorio) Then
                                Exportar = Exportar & EmpresaID & ";"
                                Exportar = Exportar & LabelCodigo.Caption & ";"
                                Exportar = Exportar & !Codigo & ";"
                                Exportar = Exportar & !Descricao & ";"
                                Exportar = Exportar & 1 & ";"
                                Exportar = Exportar & !Unidade & ";"
                                Exportar = Exportar & AjustaNum(!quantidade, 2) & ";"
                                Exportar = Exportar & AjustaNum(!Valor, 2) & ";"
                                Exportar = Exportar & AjustaNum(!Total, 2) & ";"
                                Exportar = Exportar & AjustaNum(!ValorReposicao, 2)
                                
                           End If
                           .MoveNext
                           If Not .EOF Then Exportar = Exportar & "&pedido_itens[]="
                 Loop
              End If
              .Close
              Set rstAcessoriosExportar = Nothing
              Set cmdAcessoriosExportar = Nothing
    End With
    url = UrlMobile & "table=tab_pedido_itens&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&pedido_itens[]="
    url = url & Exportar
    contentType = "text/plain;charset=utf-8"
    Set Obj = New MSXML2.XMLHTTP60
    Obj.Open "GET", url
    Obj.setRequestHeader "Content-Type", contentType
    Obj.send
    resposta = Obj.responseText
    'MsgBox resposta
    
    S_RegistraLogErros 0, "Exportando Pedido", resposta

    Retorno = FExportarRegistrosMobile(ComboCliente.id, "Cliente")
      
    Retorno = FExportarRegistrosMobile(comboObra.id, "Obra")
    
    Retorno = FExportarRegistrosMobile(1, "TotaisDiarios")
    
    Retorno = FExportarRegistrosMobile(1, "ReceitasXDespesasHeader")
    Retorno = FExportarRegistrosMobile(1, "ReceitasXDespesas")
    
    Retorno = FExportarRegistrosMobile(1, "VendasMensaisHeader")
    Retorno = FExportarRegistrosMobile(1, "VendasMensais")
    
    Retorno = FExportarRegistrosMobile(comboObra.id, "Header-GraficoCurvaABC")
    
    Retorno = FExportarRegistrosMobile(comboObra.id, "GraficoCurvaABC")
    Exit Sub
       
ErrorExport:

End Sub
Private Sub StoAbrirTabelasAuxiliares()
On Error GoTo ErrorAbrirTabelas

        Let SqlView = "Select * From Vendas_OrcamentosEquipamento " & _
                                      "Where (((Vendas_OrcamentosEquipamento.FlagExclusao)=False) and ((Vendas_OrcamentosEquipamento.ID_Empresa)=" & EmpresaID & "))"
        Set rstOrcamentoEquipamento = CreateObject("ADODB.RecordSet")
        Set rstOrcamentoEquipamento.ActiveConnection = CnnConexao
            rstOrcamentoEquipamento.Open SqlView, , adOpenKeyset, adCmdTable
        
        Let SqlView = "Select * From Vendas_OrcamentosAcessorios " & _
                                     "Where (((Vendas_OrcamentosAcessorios.FlagExclusao)=False) and ((Vendas_OrcamentosAcessorios.ID_Empresa)=" & EmpresaID & "))"

        Set rstOrcamentoAcessorios = CreateObject("ADODB.RecordSet")
        Set rstOrcamentoAcessorios.ActiveConnection = CnnConexao
             rstOrcamentoAcessorios.Open SqlView, , adOpenKeyset, adCmdTable

        Exit Sub
        
ErrorAbrirTabelas:
        S_ErroBox "Tabelas Orçamentos Equipamentos e Orçamentos Acessorios não foram abertas.", _
                  "Problema ao abrir arquivos auxiliares.", _
                  "Consistencia de Dados..."
End Sub

Private Sub SVerificaClienteBloqueado()
          Dim rstVerificaClienteBloqueado As New ADODB.Recordset
          Dim cmdVerificaClienteBloqueado As New ADODB.Command
          FlagClienteBloqueado = False
            
          Set cmdVerificaClienteBloqueado.ActiveConnection = CnnConexao
              cmdVerificaClienteBloqueado.CommandText = "SP_ReturnSituacaoCliente"
          Set rstVerificaClienteBloqueado = cmdVerificaClienteBloqueado.Execute(, ComboCliente.id, adCmdStoredProc)
          With rstVerificaClienteBloqueado
               If .RecordCount > 0 Then
                  Do While Not .EOF
                      If !ID_Situacao = 2 Then
                            MsgBox "Cliente Bloqueado. Motivo " & !Motivo, vbExclamation + vbOKOnly, "Cliente com Bloqueio"
                            FlagClienteBloqueado = True
                            ComboCliente.id = 0
                            ComboCliente.SetFocus
                            Exit Sub
                      End If
                      .MoveNext
                  Loop
               End If
          End With
          rstVerificaClienteBloqueado.Close
          Set rstVerificaClienteBloqueado = Nothing
                    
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
Private Sub SCondicaoDePagamento()
          Dim NovoValor As Currency
          Dim CountVezes As Integer
          If Len(Trim(txtCondicoesPagamento.Text)) = 0 Then txtCondicoesPagamento.Text = 0
          
          If Len(Trim(actDataInicioContrato.Text)) = 0 Then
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
                              
                      ' Validar a data pelo Fim de Semana
                      If Val(aDiaFatura(CountVezes)) = 0 Then
                            ADataE = (CDate(actDataInicioContrato.Text) + (aDiaFatura(CountVezes)))
                      Else
                            'ADataE = (CDate(actDataInicioContrato.Text) + (aDiaFatura(CountVezes) - 1))
                            ADataE = (CDate(actDataInicioContrato.Text) + (aDiaFatura(CountVezes)))
                      End If
                      Do While True
                               If Is_EndOFWeek(ADataE) Then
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
          
          S_EndOFMessage
End Sub

Private Function FReturnValorFaixa(argEquipamento As Integer, argDias As Integer) As Currency
        
        Dim rstFaixa As New ADODB.Recordset
        Dim cmdFaixa As New ADODB.Command
        Dim FaixaAnterior As Integer
        
        Set cmdFaixa.ActiveConnection = CnnConexao
            cmdFaixa.CommandText = "SPVendas_ReturnProdutosFaixas"
        Set rstFaixa = cmdFaixa.Execute(, Array(argEquipamento, EmpresaID), adCmdStoredProc)
        With rstFaixa
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                         If argDias = !Faixa Then
                            FReturnValorFaixa = !Valor
                            Exit Function
                         Else
                            FaixaAnterior = !Faixa
                         End If
                         .MoveNext
                Loop
             End If
        End With
        rstFaixa.Close
        Set rstFaixa = Nothing
        FReturnValorFaixa = 0
End Function
Private Function FReturnValorFaixaAcessorio(argAcessorio As Integer, argDias As String) As Currency
      
        Dim rstFaixaAcessorio As New ADODB.Recordset
        Dim cmdFaixaAcessorio As New ADODB.Command
        Set cmdFaixaAcessorio.ActiveConnection = CnnConexao
            cmdFaixaAcessorio.CommandText = "SPVendas_ReturnAcessoriosFaixas"
        Set rstFaixaAcessorio = cmdFaixaAcessorio.Execute(, Array(argAcessorio, argDias), adCmdStoredProc)
        With rstFaixaAcessorio
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                         If argDias = !Faixa Then
                            FReturnValorFaixaAcessorio = !Valor
                            Exit Function
                         Else
                            FReturnValorFaixaAcessorio = !Faixa
                         End If
                         .MoveNext
                Loop
             Else
                FReturnValorFaixaAcessorio = 0
             End If
        End With
        rstFaixaAcessorio.Close
        Set rstFaixaAcessorio = Nothing
End Function


Private Sub ScomboObra()
                  
                  Dim rstObra As New ADODB.Recordset
                  Dim cmdObra As New ADODB.Command
                  comboObra.Clear
                  
                  Set cmdObra.ActiveConnection = CnnConexao
                      cmdObra.CommandText = "SP_ReturnObrasCliente"
                  Set rstObra = cmdObra.Execute(, ComboCliente.id, adCmdStoredProc)
                  With rstObra
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboObra.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstObra = Nothing
                       Set cmdObra = Nothing
                  End With
                  If IDObra > 0 Then comboObra.id = IDObra
End Sub
Private Sub ScomboCliente()
                  Dim rstClienteNovo As New ADODB.Recordset
                  Dim cmdClienteNovo As New ADODB.Command
                  
                  Set cmdClienteNovo.ActiveConnection = CnnConexao
                      cmdClienteNovo.CommandText = "SPVendas_ReturnCadastroCliente"
                  Set rstClienteNovo = cmdClienteNovo.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstClienteNovo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboCliente.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstClienteNovo = Nothing
                       Set cmdClienteNovo = Nothing
                  End With
                  ComboCliente.id = IDCliente
End Sub
Private Sub SCombos()
        S_Message "Carregando clientes"
                  Dim rstCombo As New ADODB.Recordset
                  Dim cmdCombo As New ADODB.Command
                  
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroCliente_Code", "SPVendas_ReturnCadastroCliente")
                  Set rstCombo = cmdCombo.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboCliente.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombo = Nothing
                       Set cmdCombo = Nothing
                  End With
                  
        S_Message "Carregando Vendedores"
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
                  
         S_Message "Carregando Transportadoras"
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = "SP_Transportadora"
                  Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboTransportadora.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombo = Nothing
                       Set cmdCombo = Nothing
                  End With
       
           S_Message "Carregando Natureza de Operação"
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = "SPReturn_TabelaNaturezaOperacao"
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
      S_Message "Carregando Bancos..."
               Set cmdCombo.ActiveConnection = CnnConexao
                   cmdCombo.CommandText = "Pesquisa_Bancos"
               Set rstCombo = cmdCombo.Execute(, Array(EmpresaID), adCmdStoredProc)
               With rstCombo
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComboBanco.DataArray = .GetRows(.RecordCount)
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
                       ComboFormaPagamento.DataArray = .GetRows(.RecordCount)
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

          Let Busca = InputBox("Informe o número do Pedido que deseja localizar.", "Busca pelo Número do Pedido.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              With rstOrcamento
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "ID_Orcamento=" & Busca
                     If Not .EOF Then
                        SToLoad
                     Else
                         S_ErroBox "Nenhum Pedido foi encontrado com o número pedido.", _
                                   "Refaça a busca ou chame relatórios e verique se existe o pedido que procura.", _
                                   "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                           "O que foi informado não é número de Pedido.", _
                           "Busca cancelada..."
         End If

        S_EndOFMessage
End Sub


Private Sub ActDataEntrega_GotFocus()
        With ActDataEntrega
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActDataEntrega_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboTransportadora.SetFocus
End Sub

Private Sub ActDataEntrega_LostFocus()
         ActDataEntrega.BackColor = IniColorLostFocus
End Sub

Private Sub actDataInicioContrato_GotFocus()
        With actDataInicioContrato
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub actDataInicioContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then MaskHorario.SetFocus
End Sub

Private Sub actDataInicioContrato_LostFocus()
        actDataInicioContrato.BackColor = IniColorLostFocus
        SCalculaVencimentoContrato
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

Private Sub butCepObra_Click()
        If MasCepObra.Text <> "_____-___" Then
                F_Cep F_OnlyNumbers(MasCepObra.Text)
                If CEP_Retorno = "1" Then
                     If Not IsNull(CEP_Rua) Then txtEnderecoObra.Text = CEP_Logradouro
                     If Not IsNull(CEP_Bairro) Then txtBairroObra.Text = CEP_Bairro
                     If Not IsNull(CEP_Cidade) Then txtCidadeObra.Text = CEP_Cidade
                     If Not IsNull(CEP_Estado) Then txtEstadoObra.Text = CEP_Estado
                     txtEnderecoObra.SetFocus
                Else
                     S_ErroBox "CEP não encontrado na base dos Correios.", _
                               "Informe um CEP existente.", _
                               "Validação de CEP"
                     MasCepObra.SetFocus
                End If
        End If
End Sub

Private Sub ChkDadosCliente_Click()
On Error Resume Next

        If ChkDadosCliente.Value = 1 Then
                TxtNomeObra.Text = IIf(IsNull(ComboCliente.Text), vbNullString, ComboCliente.Text)
                txtEnderecoObra.Text = IIf(IsNull(txtEndereço.Text), vbNullString, txtEndereço.Text)
                txtNroObra.Text = IIf(IsNull(txtNroCliente.Text), vbNullString, txtNroCliente.Text)
                txtBairroObra.Text = IIf(IsNull(txtBairro.Text), vbNullString, txtBairro.Text)
                txtCidadeObra.Text = IIf(IsNull(txtCidade.Text), vbNullString, txtCidade.Text)
                txtEstadoObra.Text = IIf(IsNull(txtEstado.Text), vbNullString, txtEstado.Text)
                txtComplementoObra.Text = IIf(IsNull(ComboCliente.Column(9)), vbNullString, ComboCliente.Column(9))
                txtNroObra.Text = IIf(IsNull(ComboCliente.Column(10)), vbNullString, ComboCliente.Column(10))
                If Not IsNull(ComboCliente.Column(8)) Then
                    MasCepObra.Text = IIf(IsNull(ComboCliente.Column(8)), vbNullString, Left(ComboCliente.Column(8), 5) & "-" & Right(ComboCliente.Column(8), 3))
                    
                End If
        Else
                TxtNomeObra.Text = vbNullString
                MasCepObra.Mask = vbNullString: MasCepObra.Text = vbNullString: MasCepObra.Mask = cMaskCep
                MasCepObra.Mask = vbNullString
                txtEnderecoObra.Text = vbNullString
                txtNroObra.Text = vbNullString
                txtComplementoObra.Text = vbNullString
                txtBairroObra.Text = vbNullString
                txtCidadeObra.Text = vbNullString
                txtEstadoObra.Text = vbNullString
        End If
        TxtNomeObra.SetFocus
End Sub

Private Sub chkMarcarEquipamentos_Click()
        
        Dim Forloop As Integer
        If chkMarcarEquipamentos.Value Then
                  With MSHFlexGridEncerramento
                        For CountDetalhes = 1 To .Rows - 1
                                .Row = CountDetalhes
                                For Forloop = 0 To .Cols - 1
                                     .Col = Forloop
                                     .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                                     .CellForeColor = vbBlack 'Muda a Cor da Letra
                                Next
                        Next
                 End With
        Else
                  With MSHFlexGridEncerramento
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
End Sub

Private Sub ComboBanco_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then ComboNaturezaOperacao.SetFocus
End Sub

Private Sub ComboFormaPagamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboSubGrupo.SetFocus
End Sub

Private Sub ComboNaturezaOperacao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
             If txtFatura.Text = vbNullString Then mcroundbuttonMenu(13).SetFocus
         End If
End Sub


Private Sub ComboPatrimonios_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               If ComboPatrimonios.id = 0 Then
                  S_ErroBox "Este Patrimonio não está disponivel ou não existe no cadastro.", _
                            "Consulte o Patrimonio no cadastro de Equipamentos.", _
                            "Consistencia de Dados..."
                  ComboPatrimonios.Text = vbNullString
                  ComboPatrimonios.SetFocus
                  Exit Sub
               
               End If
               With MSHFlexGridOrcamento
                           .TextMatrix(.Row, 3) = ComboPatrimonios.Text
                            ComboPatrimonios.Visible = False
                           .Col = 3: .SetFocus
                End With
         End If
End Sub

Private Sub ComboSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboBanco.SetFocus
End Sub

Private Sub ComboTransportadora_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValorFrete.SetFocus
End Sub

Private Sub ComboVendedor_GotFocus()
        WhereIm = False
End Sub

Private Sub ComboVendedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actDataInicioContrato.SetFocus
End Sub


Private Sub CommandButtonCadaster_Click(Index As Integer)
        Select Case Index
               Case 0
                        With ToolsSensitiveSearchCadastros
                                .PassVarWhoForm = Me.Name
                                .PassVarWhoField = "Cliente"
                                .Show
                         End With
               Case 1
                        Dim rstTodasObra As New ADODB.Recordset
                        Dim cmdTodasObra As New ADODB.Command
                        
                        Set cmdTodasObra.ActiveConnection = CnnConexao
                            cmdTodasObra.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroObras_Code", "SPVendas_ReturnCadastroObras")
                        Set rstTodasObra = cmdTodasObra.Execute(, Array(EmpresaID), adCmdStoredProc)
                        With rstTodasObra
                             If .RecordCount > 0 Then
                                .MoveLast: .MoveFirst
                                comboObra.DataArray = .GetRows(.RecordCount)
                             End If
                             .Close
                             Set rstTodasObra = Nothing
                             Set cmdTodasObra = Nothing
                        End With
               Case 2
                      FrameCadastroClientes.Visible = True
                      FrameCadastroClientes.Top = 1560
                      txtCnpjCliente.SetFocus
               Case 3
                    If ComboCliente.id > 0 Then
                       FrameCadastroObras.Visible = True
                       FrameCadastroObras.Top = 1560
                       TxtNomeObra.SetFocus
                    Else
                            S_ErroBox "Para cadastrar uma Obra informe o campo Cliente.", _
                                      "Informe o cliente para cadastrar a Obra.", _
                                      "Consistencia de Dados..."
                            Exit Sub
                    End If
               Case 4
                   
               Case 5
                    
        End Select
End Sub

Private Sub LabelTotalOrcamento_Change()
        'mcroundbuttonMenu(13).Enabled = CDbl(LabelTotalOrcamento.Caption)
         'mcroundbuttonMenu(13).Enabled = Len(Trim(txtFatura.Text)) > 0
End Sub
Private Sub MasCepObra_GotFocus()
        With MasCepObra
            .SelLength = MasCepObra.MaxLength
            .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub MasCepObra_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtEnderecoObra.SetFocus
End Sub

Private Sub MasCepObra_LostFocus()
        MasCepObra.BackColor = IniColorLostFocus
End Sub


Private Sub MaskCepCliente_GotFocus()
       With MaskCepCliente
            .SelLength = MasCepObra.MaxLength
            .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub MaskCepCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEnderecoCliente.SetFocus
End Sub

Private Sub MaskCepCliente_LostFocus()
         MaskCepCliente.BackColor = IniColorLostFocus
End Sub

Private Sub MaskHorario_GotFocus()
        With MaskHorario
            .SelLength = MaskHorario.MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub MaskHorario_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               txtDiasContrato.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub MaskHorario_LostFocus()
         MaskHorario.BackColor = IniColorLostFocus
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        Select Case Index
               Case 37: GerarOrdemServico
               Case 36: FrameCancelamento.Visible = False
               Case 35: SToCancelaPedido
               Case 34: SToCancelaFatura
               Case 33: FrameGerarDuplicata.Visible = False
               Case 32: mcroundbuttonMenu(32).Enabled = False: SGerarFatura 1
               Case 31: mcroundbuttonMenu(31).Enabled = False: SGerarFatura 2
               Case 29: SGerarContrato True
               Case 28: SGerarContrato False
               Case 27: GerarComprovante
               Case 26: GerarBoletos   'IncluirBoleto (EventosBoletos.txtTx2.Text) 'GerarBoletos
               Case 25: FrameCadastroClientes.Visible = False: SCadastroCliente
               Case 24: FrameCadastroClientes.Visible = False: ComboCliente.SetFocus
               Case 23: FrameCadastroObras.Visible = False: SCadastroObra
               Case 22: FrameCadastroObras.Visible = False: comboObra.SetFocus
               Case 19: SEncerrarContrato
               Case 18: FrameEncerrarContrato.Visible = False
               Case 17
                    If vrtSituacao.Text = "ENCERRADO" Or vrtSituacao.Text = "CANCELADO" Then
                       S_ErroBox "Contrato já Encerrado ou Cancelado. Não pode ser Encerrado. ", _
                                 "Verifique o Status do Contrato.", _
                                 "Validação de Campo..."
                        Exit Sub
                    End If
'                    If txtFatura.Text = "" Then
'                        'if EmpresaCNPJ <> "02.776.135/0001-79" or EmpresaCNPJ = "21.182.022/0001-90"  And EmpresaNome <> "FERNANDA DA SILVA SAMBO-ME" Then
'                       S_ErroBox "Contrato não foi faturado ainda. Não pode ser Encerrado. ", _
'                                 "Verifique o campo Fatura do Contrato.", _
'                                 "Validação de Campo..."
'                        Exit Sub
'                    End If
                    FrameEncerrarContrato.Visible = True: FrameEncerrarContrato.Top = 120
                    TxtContratoEncerrado.Text = txtContrato.Text & "/" & txtSubContrato.Text: ActDataEncerramentoContrato.Text = Date
                    SCarregarEquipamentosEncerramento
                    txtMotivoEncerramento.Text = "DEVOLUÇÃO"
                    txtMotivoEncerramento.SetFocus
               Case 16: STermoEntrega False
               Case 15: STermoEntrega True
               Case 14: SConsultarFatura
               Case 13
                     If MsgBox("Confirma Emissão da Fatura?", _
                               vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                               "Gerar Fatura...") = vbNo Then GoTo GoSToNaoGerar
                   
                     If Len(txtFatura.Text) > 0 Then
                              S_ErroBox "Ja foi Gerado Fatura para esse Contrato. ", _
                                        "Verifique o campo Fatura na tela.", _
                                        "Validação de Campo..."
                             Exit Sub
                     End If
                     If txtCondicoesPagamento.Text = vbNullString Or ComboSubGrupo.id = 0 Or ComboBanco.id = 0 Or ComboNaturezaOperacao.id = 0 Then
                              S_ErroBox "Há campos para gerar a Fatura em branco. Todos os campos são obrigatórios. ", _
                                        "Verifique os campos na tela da Fatura.", _
                                        "Validação de Campo..."
                             Exit Sub
                     End If
                     If MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Row - 1, 0) = "" Or MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Row - 1, 0) = "0" Then
                            S_ErroBox "Fatura com Valor Zero. Verifique os dados para gerar a Fatura . ", _
                                      "Verifique os campos na tela da Fatura.", _
                                      "Validação de Campo..."
                             Exit Sub
                     End If
                     mcroundbuttonMenu(13).Enabled = False
                   
                     'Set rstControleSerieFaturas = CreateObject("ADODB.RecordSet")
                     'Set rstControleSerieFaturas.ActiveConnection = CnnConexao
                     '    rstControleSerieFaturas.Open SqlView, , adOpenKeyset, adCmdTable
                     'With rstControleSerieFaturas
                          If FlagControleSerieFaturas Then
                                FrameGerarDuplicata.Visible = True:
                                mcroundbuttonMenu(31).Enabled = True: mcroundbuttonMenu(32).Enabled = True
                                FrameGerarDuplicata.Top = 0
                                If FlagDescricaoUnicaFatura Then
                                   labDescricaoFatura.Visible = True
                                   txtDescricaoFatura.Visible = True
                                   txtDescricaoFatura.SetFocus
                                Else
                                   labDescricaoFatura.Visible = False
                                   txtDescricaoFatura.Visible = False
                                End If
                          Else
                                SGerarFatura 1
                          End If
                     'End With
                     'rstControleSerieFaturas.Close
                     
                     mcroundbuttonMenu(13).Enabled = True
               Case 12
                       SCalculoTotalNaGrade
                       If vrtSituacao.Text = "ENCERRADO" Or vrtSituacao.Text = "CANCELADO" Then
                            S_ErroBox "Contrato já Encerrado ou Cancelado. Não pode gerar Nota Fiscal. ", _
                                      "Verifique o Status do Contrato.", _
                                      "Validação de Campo..."
                             Exit Sub
                      End If
               
                      FaturamentoNfe.Show
                      FaturamentoNfe.txtContrato.Text = F_Zero(txtContrato.Text, 5)
                      FaturamentoNfe.CboNaturezaOperacao.id = 400   ' "REMESSA DE BEM DO ATIVO IMOBILIZADO P/ USO FORA DO ESTABELECIMENTO"
                      FaturamentoNfe.cboTipoOperacaoDestino.id = 1
                      FaturamentoNfe.CboPesquisar.id = 1
                      FaturamentoNfe.txtInformacoesComplementaresContribuinte.Text = FaturamentoNfe.txtInformacoesComplementaresContribuinte.Text & " OBRA " & comboObra.Text & vbCrLf & "CONTRATO: " & F_Zero(txtContrato.Text, 5) & vbCrLf & "PERIODO LOCACAO: " & actDataInicioContrato.Text & " a " & txtVencimentoLocacao.Text
                      If Len(FaturamentoNfe.txtCnpjCliente.Text) <= 14 Then FaturamentoNfe.ChkClienteIsento.Value = 1
                      SToExit
                      
               Case 11: SGerarContrato True
               Case 10:
                       Dim contratorenovar As String
                       contratorenovar = txtContrato.Text
                       SToExit
                       VendasOrcamentosRenovacao.Show: VendasOrcamentosRenovacao.txtContratoRenovar.Text = contratorenovar: VendasOrcamentosRenovacao.txtContratoRenovar.SetFocus
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave False
               Case 6
                       If vrtSituacao.Text = "CANCELADO" And EmpresaCNPJ <> "11.238.694/0001-16" And EmpresaCNPJ <> "16.966.119/0001-53" Then
                           S_ErroBox "Contrato já Encerrado ou Cancelado. Não pode ser Encerrado gerar Renovação. ", _
                                     "Verifique o Status do Contrato.", _
                                     "Validação de Campo..."
                            Exit Sub
                       End If
                      'SToCancelaPedido
                       FrameCancelamento.Visible = True: FrameCancelamento.Top = 0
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


Private Sub MSHFlexGridAcessorios_DblClick()
        Dim xExcluir As String
        MSHFlexGridAcessorios.Col = 0
        If MSHFlexGridAcessorios.CellForeColor <> vbRed Then
                If vrtSituacao.Text = "CANCELADO" Or vrtSituacao.Text = "ENCERRADO" Then
                        S_ErroBox "Orçamento Encerrado ou Cancelado não pode excluir equipamentos", _
                                  "Equipamento não pode ser excluido.", _
                                  "Validação de Campo..."
                        Exit Sub
                End If
                If txtFatura.Text <> vbNullString Then
                        S_ErroBox "Orçamento Faturado não pode ser alterado.", _
                                  "Acessório não pode ser excluido.", _
                                  "Validação de Campo..."
                        Exit Sub
                End If
        End If

        With MSHFlexGridAcessorios
             .Col = 0
             Let xExcluir = .Text
             If .Text = "" Then Exit Sub
             .Col = 1
             Let xExcluir = xExcluir & " - " & .Text

             If MsgBox(xExcluir & vbCrLf & "Deseja Realmente excluir este Acessório?", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridOrcamento

             S_Message "Excluido da grade..."
                       .RemoveItem .Row
                       .AddItem vbNullString
             SCalculoTotalNaGrade
        End With

GoMSHFlexGridOrcamento:
                        S_EndOFMessage
End Sub

Private Sub MSHFlexGridAcessorios_GotFocus()
        WhereAcessorios = True
        WhereIm = True
End Sub

Private Sub MSHFlexGridAcessorios_KeyPress(KeyAscii As Integer)
       
          On Error GoTo errMshfDetalhesKeyPress
          
          Dim QuantidadeXValor As Currency
          'Dim Cmd As New ADODB.Command

          With MSHFlexGridAcessorios
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 1 'Código
                                         If Trim(.Text) = vbNullString Then
                                            txtCondicoesPagamento.SetFocus
                                         Else
                                            Dim rstAcessorios As New ADODB.Recordset
                                            Dim CmdAcessorios As New ADODB.Command
                                            
                                            Set CmdAcessorios.ActiveConnection = CnnConexao
                                                CmdAcessorios.CommandText = "SPVendas_ReturnComponentes"
                                            Set rstAcessorios = CmdAcessorios.Execute(, Array(.TextMatrix(.Row, 1)), adCmdStoredProc)
                                            If rstAcessorios.RecordCount > 0 Then
                                               .TextMatrix(.Row, 0) = rstAcessorios!ID_Componente
                                               .TextMatrix(.Row, 2) = IIf(IsNull(rstAcessorios!DescricaoResumida), vbNullString, rstAcessorios!DescricaoResumida)
                                               .TextMatrix(.Row, 3) = IIf(IsNull(rstAcessorios!Unidade), vbNullString, rstAcessorios!Unidade)
                                               .TextMatrix(.Row, 5) = Format(FReturnValorFaixaAcessorio(.TextMatrix(.Row, 0), IIf(Len(Trim(txtDiasContrato.Text)) = 0, 0, txtDiasContrato.Text)), cMaskCurrency)
                                               .TextMatrix(.Row, 6) = 0
                                               .TextMatrix(.Row, 7) = 0
                                               .TextMatrix(.Row, 9) = Format(IIf(IsNull(rstAcessorios!Valor), vbNullString, rstAcessorios!Valor), cMaskCurrency)
                                               
                                               .Col = 4:  .SetFocus
                                               S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                            Else
                                                S_ErroBox "Acessório não foi localizado...", _
                                                          "Verique o Cadastro de Acessórios.", _
                                                          "Busca sem Sucesso."
                                                .Col = 1: .Text = vbNullString: .SetFocus
                                            End If
                                            rstAcessorios.Close
                                            Set rstAcessorios = Nothing
                                            Set CmdAcessorios = Nothing
                                          End If
                                     Case 2 'Descricao
                                          .Col = 3: .SetFocus
                                          S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                     Case 3 'Unidade
                                          .Col = 4:  .SetFocus
                                          S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                     Case 4 'Quantidade
                                          If Trim(.Text) = vbNullString Then .Text = 1
                                          .Col = 5:  .SetFocus
                                          S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                     Case 5 'Valor
                                          If Trim(.Text) = vbNullString Then
                                             S_ErroBox "Não foi informado o valor...", _
                                                       "Informe o valor para este Acessorio.", _
                                                       "Validação de Campos"
                                             Let FlagAcessorio = True
                                             .Col = 5:  .SetFocus
                                             S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                          Else
                                             .TextMatrix(.Row, 5) = Format(.TextMatrix(.Row, 5), cMaskCurrency)
                                             .TextMatrix(.Row, 7) = Format((IIf(.TextMatrix(.Row, 5) = vbNullString, 0, .TextMatrix(.Row, 5)) _
                                                                   * IIf(.TextMatrix(.Row, 4) = vbNullString, 0, .TextMatrix(.Row, 4))) _
                                                                   - IIf(.TextMatrix(.Row, 6) = vbNullString, 0, .TextMatrix(.Row, 6)), cMaskCurrency)
                                             .Col = 6
                                             S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                          End If
                                     Case 6 'Desconto
                                          If Trim(.Text) = vbNullString Then .Text = 0
                                          If Trim(.Text) <> vbNullString Then
                                             .TextMatrix(.Row, 7) = Format((IIf(.TextMatrix(.Row, 5) = vbNullString, 0, .TextMatrix(.Row, 5)) _
                                                                   * IIf(.TextMatrix(.Row, 4) = vbNullString, 0, .TextMatrix(.Row, 4))) _
                                                                   - IIf(.TextMatrix(.Row, 6) = vbNullString, 0, .TextMatrix(.Row, 6)), cMaskCurrency)
                                                                   
                                          End If
                                          .Col = 7
                                          S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                     Case 7 'Total
                                          .TextMatrix(.Row, 7) = Format((IIf(.TextMatrix(.Row, 5) = vbNullString, 0, .TextMatrix(.Row, 5)) _
                                                                * IIf(.TextMatrix(.Row, 4) = vbNullString, 0, .TextMatrix(.Row, 4))) _
                                                                - IIf(.TextMatrix(.Row, 6) = vbNullString, 0, .TextMatrix(.Row, 6)), cMaskCurrency)
                                           .AddItem vbNullString
                                           If .Row + 1 = .Rows Then
                                           
                                              .Row = .Rows - 1
                                           Else
                                              .Row = .Row + 1
                                           End If
                                           SCalculoTotalNaGrade
                                           SLastLine MSHFlexGridAcessorios
                                           S_FlexColor RGB(193, 233, 239), RGB(255, 255, 255), MSHFlexGridAcessorios
                                           
                                           .Col = 1
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                             End Select
                        Case vbKeyBack
                                If .Col = 1 Or .Col = 4 Or .Col = 5 Or .Col = 6 Then
                                    If Trim(.Text) <> vbNullString Then
                                       S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                       .Text = vbNullString    'Left(.Text, Len(.Text) - 1)
                                    End If
                                End If
                        Case 44
                             If .Col = 5 Or .Col = 6 Then .Text = .Text + Chr(KeyAscii)
                        Case Else
                             If .Col = 1 Then .Text = .Text + Chr(KeyAscii)
                             If .Col = 4 Or .Col = 5 Or .Col = 6 Then
                                If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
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

Private Sub MSHFlexGridDevolvido_Click()
        FrameDevolvido.Visible = False
End Sub

Private Sub MSHFlexGridEncerramento_Click()
          
         If MSHFlexGridEncerramento.Col = 7 Then
         
         Else
                Dim Forloop As Integer
                With MSHFlexGridEncerramento
                       For Forloop = 0 To .Cols - 1
                            .Col = Forloop
                            .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                            .CellForeColor = vbBlack 'Muda a Cor da Letra
                       Next
                End With
        End If
End Sub

Private Sub MSHFlexGridEncerramento_KeyPress(KeyAscii As Integer)
          On Error GoTo errMshfEncerramentoKeyPress
      
          'Dim Axcont As Integer
          'Dim CelulaAnterior As Integer
          'Dim EquipaAnt As String
          'Dim EquipamentoLancado As Boolean
          'Dim QuantidadeXValor As Currency
          'Dim Cmd As New ADODB.Command

          With MSHFlexGridEncerramento
                 Select Case KeyAscii
                           Case vbKeyBack
                                If .Col = 7 Then
                                   If Trim(.Text) <> vbNullString Then
                                      .Text = Left(.Text, Len(.Text) - 1)
                                   End If
                                End If
                               
                           Case 44
                                If .Col = 7 Then .Text = .Text + Chr(KeyAscii)
                           Case Else
                                If .Col = 7 Then .Text = .Text + Chr(KeyAscii)
                 End Select
            End With
            Exit Sub

errMshfEncerramentoKeyPress:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro na celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub

End Sub


Private Sub MSHFlexGridOrcamento_GotFocus()
        WhereIm = True
        WhereAcessorios = False
End Sub


Private Sub SCalculoTotalNaGrade()

          On Error Resume Next
          
          Dim pContadorLoop As Currency
          Dim xQuantidade As Integer
          Dim xValor As Currency

          TotalSubLocado = 0
          If txtValorDesconto.Text = "" Then txtValorDesconto.Text = 0
          LabelTotalEquipamento.Caption = "0,00"
          LabelTotalAcessorio.Caption = "0,00"
          LabelTotalFreteSeguro.Caption = "0,00"
          LabelTotalOrcamento.Caption = "0,00"
          With MSHFlexGridOrcamento
                For pContadorLoop = 1 To .Rows - 1
                    .TextMatrix(pContadorLoop, 9) = Format((IIf(Trim(.TextMatrix(pContadorLoop, 6)) = vbNullString, 0, .TextMatrix(pContadorLoop, 6)) _
                                                 * IIf(Trim(.TextMatrix(pContadorLoop, 7)) = vbNullString, 0, .TextMatrix(pContadorLoop, 7))), cMaskCurrency)

                     LabelTotalEquipamento.Caption = Format(CDbl(LabelTotalEquipamento.Caption) + CDbl(.TextMatrix(pContadorLoop, 9)), cMaskCurrency)
                     If .TextMatrix(pContadorLoop, 8) <> vbNullString Then
                         TotalSubLocado = TotalSubLocado + CDbl(.TextMatrix(pContadorLoop, 8))
                     End If
                Next
          End With

          With MSHFlexGridAcessorios
                For pContadorLoop = 1 To .Rows - 1
                     If .TextMatrix(pContadorLoop, 1) = vbNullString Then Exit For
                     .TextMatrix(pContadorLoop, 7) = Format((IIf(.TextMatrix(pContadorLoop, 5) = vbNullString, 0, .TextMatrix(pContadorLoop, 5)) _
                                                    * IIf(.TextMatrix(pContadorLoop, 4) = vbNullString, 0, .TextMatrix(pContadorLoop, 4))) _
                                                    - IIf(.TextMatrix(pContadorLoop, 6) = vbNullString, 0, .TextMatrix(pContadorLoop, 6)), cMaskCurrency)

                     LabelTotalAcessorio.Caption = Format(CDbl(LabelTotalAcessorio.Caption) + CDbl(.TextMatrix(pContadorLoop, 7)), cMaskCurrency)
                Next
           End With
           LabelTotalFreteSeguro.Caption = Format(IIf(IsNull(txtValorFrete.Text), 0, CDbl(txtValorFrete.Text)) + IIf(IsNull(txtValorSeguro.Text), 0, CDbl(txtValorSeguro.Text)), cMaskCurrency)
           LabelTotalOrcamento.Caption = Format(CDbl(LabelTotalEquipamento.Caption) + CDbl(LabelTotalAcessorio.Caption) + CDbl(LabelTotalFreteSeguro.Caption) - CDbl(LabelTotalDesconto.Caption), cMaskCurrency)
           
           S_EndOFMessage
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        On Error GoTo errSLastLine

        Let CountLine = 0
        aGrade.SetFocus
        For CountLine = 1 To aGrade.Rows - 1
            SendKeys "{DOWN}", True
        Next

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
        S_Message "Cria o cabecalho..."
                  With MSHFlexGridOrcamento
                       .Clear: .Rows = 2: .Cols = 16: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Código": .ColWidth(1) = 1350: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Descrição": .ColWidth(2) = 4620: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Patrimônio": .ColWidth(3) = 1300: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Unid.": .ColWidth(4) = 600: .ColAlignment(4) = flexAlignLeftCenter
                       .Col = 5: .Text = "Vr. Venda": .ColWidth(5) = 1150: .ColAlignment(5) = flexAlignRightCenter
                       .Col = 6: .Text = "Qtde": .ColWidth(6) = 650: .ColAlignment(6) = flexAlignRightCenter
                       .Col = 7: .Text = "Valor": .ColWidth(7) = 1000: .ColAlignment(7) = flexAlignRightCenter
                       .Col = 8: .Text = "SubLoc.": .ColWidth(8) = 950: .ColAlignment(8) = flexAlignRightCenter
                       .Col = 9: .Text = "Total": .ColWidth(9) = 1100: .ColAlignment(9) = flexAlignRightCenter
                       .Col = 10: .ColWidth(10) = 0
                       .Col = 11: .ColWidth(11) = 0
                       .Col = 12: .ColWidth(12) = 0
                       .Col = 13: .ColWidth(13) = 0
                       .Col = 14: .ColWidth(14) = 0
                       .Col = 15: .ColWidth(15) = 0
                       .Row = 1: .Col = 2
                   End With

                   With MSHFlexGridAcessorios
                        .Clear: .Rows = 2: .Cols = 13: .Row = 0
                        .Col = 0: .ColWidth(0) = 0
                        .Col = 1: .Text = "Código": .ColWidth(1) = 1900: .ColAlignment(1) = flexAlignLeftCenter
                        .Col = 2: .Text = "Descrição": .ColWidth(2) = 5720: .ColAlignment(2) = flexAlignLeftCenter
                        .Col = 3: .Text = "Unid.": .ColWidth(3) = 700: .ColAlignment(3) = flexAlignLeftCenter
                        .Col = 4: .Text = "Qtde": .ColWidth(4) = 800: .ColAlignment(4) = flexAlignRightBottom
                        .Col = 5: .Text = "Valor": .ColWidth(5) = 1200: .ColAlignment(5) = flexAlignRightBottom
                        .Col = 6: .Text = "Desconto": .ColWidth(6) = 1200: .ColAlignment(6) = flexAlignRightBottom
                        .Col = 7: .Text = "Total": .ColWidth(7) = 1200: .ColAlignment(7) = flexAlignRightBottom
                        .Col = 8: .ColWidth(8) = 0
                        .Col = 9: .ColWidth(9) = 0
                        .Col = 10: .ColWidth(10) = 0
                        .Col = 11: .ColWidth(11) = 0
                        .Col = 12: .ColWidth(12) = 0
                        
                        .Row = 1: .Col = 2
                    End With
        S_EndOFMessage
End Sub
Private Sub SGradeEquipamentoDevolvido()

        With MSHFlexGridDevolvido
             .Clear: .Rows = 2: .Cols = 3: .Row = 0
             .Col = 0: .ColWidth(0) = 0
             .Col = 1: .Text = "Qtde": .ColWidth(1) = 1480: .ColAlignment(0) = flexAlignCenterCenter
             .Col = 2: .Text = "Data Devolução": .ColWidth(2) = 2500: .ColAlignment(0) = flexAlignCenterCenter
             .Row = 1: .Col = 2
         End With
End Sub

Private Sub SGradeCondicoesPagamento()
        With MSHFlexGridPagamento
             .Clear: .Rows = 2: .Cols = 3: .Row = 0
             .Col = 0: .ColWidth(0) = 1500: .Text = "Valor": .ColAlignment(0) = flexAlignRightCenter
             .Col = 1: .ColWidth(1) = 1500: .Text = "Data": .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .ColWidth(2) = 1462: .Text = "Semana.": .ColAlignment(2) = flexAlignLeftCenter
             .Row = 1: .Col = 0
        End With
End Sub

Private Sub SGradeUltimosPedidos()
        S_Message "Lista dos últimos Pedidos e Condições de Pagamento..."
        With MSHFlexGridUltimosOrcamentos
             .Clear: .Rows = 2: .Cols = 3: .Row = 0
             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
             .Col = 1: .Text = "Nro Orç.": .ColWidth(1) = 900: .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .Text = "Data": .ColWidth(2) = 1350: .ColAlignment(2) = flexAlignCenterCenter
        End With

End Sub

Private Sub SGradeEncerramento()
         With MSHFlexGridEncerramento
                .Clear: .Rows = 2: .Cols = 9: .Row = 0
                .Col = 0: .ColWidth(0) = 0
                .Col = 1: .Text = "Código": .ColWidth(1) = 1500: .ColAlignment(1) = flexAlignLeftCenter
                .Col = 2: .Text = "Descrição": .ColWidth(2) = 5630: .ColAlignment(2) = flexAlignLeftCenter
                .Col = 3: .Text = "Patrimônio": .ColWidth(3) = 1200: .ColAlignment(3) = flexAlignLeftCenter
                .Col = 4: .Text = "Unid.": .ColWidth(4) = 700: .ColAlignment(4) = flexAlignLeftCenter
                .Col = 5: .Text = "Vr. Venda": .ColWidth(5) = 1400: .ColAlignment(5) = flexAlignRightCenter
                .Col = 6: .Text = "Qtde": .ColWidth(6) = 700: .ColAlignment(6) = flexAlignRightCenter
                .Col = 7: .Text = "Observação": .ColWidth(7) = 4740: .ColAlignment(7) = flexAlignLeftCenter
                .Col = 8: .ColWidth(8) = 0
                .Row = 1: .Col = 2
        End With
        S_EndOFMessage
End Sub

Private Function FOrcamento(argString As String) As Boolean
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
                 
                 Case "Cliente"
                      If ComboCliente.id = 0 Then
                         S_ErroBox "O Cliente não foi informado.", _
                                   "É necessário informar um cliente para o Pedido.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                      If Left(EmpresaNome, 7) <> "CASSIUS" Then
                            If IDCliente <> 0 And IDCliente <> ComboCliente.id Then
                                  ComboCliente.id = IDCliente
                                  S_ErroBox "O Cliente não pode ser alterado.", _
                                            "Depois de gravado o Pedido, o cliente não pode ser alterado.", _
                                            "Validação de Campos"
                                  Let Flag = False
                            End If
                       End If
                       If ComboCliente.Column(8) = "" Or ComboCliente.Column(8) = "_____-___" And EmpresaNome = "A. G Locação de Maquinas e Equipamentos Eireli. EPP" Then
                           S_ErroBox "O Endereço deste Cliente não foi informado o CEP.", _
                                     "É necessário informar um CEP no cadastro do Cliente.", _
                                     "Validação de Campos"
                         Let Flag = False
                       End If
                 Case "CepCadastroCliente"
                       If MaskCepCliente.Text = "" Or MaskCepCliente.Text = "_____-___" Then
                            S_ErroBox "O Endereço deste Cliente não foi informado o CEP.", _
                                     "É necessário informar um CEP no cadastro do Cliente.", _
                                     "Validação de Campos"
                           Let Flag = False
                       End If
                                       
                 Case "VencimentoLocacao"
                        If txtVencimentoLocacao.Text = vbNullString Then
                             S_ErroBox "Vencimento do Contrato não foi informado...", _
                                       "É necessário informar Vencimento do Contrato.", _
                                       "Validação de Campos"
                             Let Flag = False
                         End If
                 Case "DiasContrato"
                 
                 Case "DataFimRenovacao"
                 
                 
                 Case "ContratoRenovacao"
                 
                  Case "Obra"
                      If comboObra.id = 0 Then
                        S_ErroBox "Não foi informada nenhuma Obra...", _
                                  "É necessário informar uma Obra.", _
                                  "Validação de Campos"
                        Let Flag = False
                      End If
                Case "Contrato"
                      If Len(Trim(txtContrato.Text)) > 0 And Len(Trim(txtSubContrato.Text)) = 0 Then
                           S_ErroBox "Foi informado o Contrato, mas não foi informado o campo Sequencia do Contrato...", _
                                     "É necessário informar este campo.", _
                                     "Validação de Campos"
                        Let Flag = False
                      End If
                      
                      If Len(Trim(txtContrato.Text)) = 0 Then
                           S_ErroBox "Não foi informado o Contrato...", _
                                     "É necessário informar este campo.", _
                                     "Validação de Campos"
                        Let Flag = False
                      End If
                      
                       Rem *** Consiste se o Contrato Não existe no Sistema em Outro Cliente ***
                       Dim rstConsisteContrato As New ADODB.Recordset
                       Dim cmdConsisteContrato As New ADODB.Command
                        
                       Set cmdConsisteContrato.ActiveConnection = CnnConexao
                           cmdConsisteContrato.CommandText = "SP_ReturnContratosConsistencia"
                       Set rstConsisteContrato = cmdConsisteContrato.Execute(, txtContrato.Text, adCmdStoredProc)
                       With rstConsisteContrato
                             If .RecordCount > 1 Then
                                .MoveLast: .MoveFirst
                                Do While Not .EOF
                                         If ComboCliente.id <> !ID_Cliente Then
                                             S_ErroBox "O Contrato " & txtContrato.Text & " já pertence ao cliente. " & !Cliente, _
                                                       "Atenção: Será preciso verificar o ultimo contrato lançado.", _
                                                       "Validação de Campos"
                                              Let Flag = False
                                              Exit Do
                                         End If
                                         .MoveNext
                                Loop
                             End If
                             .Close
                             Set rstConsisteContrato = Nothing
                             Set cmdConsisteContrato = Nothing
                          End With
          End Select

          If Not Flag Then
             Select Case argString
                    Case "Cnpj": txtCnpjCliente.SetFocus
                    Case "Cliente": ComboCliente.SetFocus
                    Case "CepCadastroCliente": FrameCadastroClientes.Visible = True: FrameCadastroClientes.Top = 120: MaskCepCliente.SetFocus
                    Case "Obra": comboObra.SetFocus
                    Case "Contrato": ComboCliente.SetFocus
                    Case "VencimentoLocacao": txtDiasContrato.SetFocus
            End Select
          End If

          FOrcamento = Flag
          S_EndOFMessage
End Function

Private Sub SToCancelaFatura()

        On Error GoTo GoSToExclude

        If Trim(vrtIDOrcamento.Text) = vbNullString Then
           S_ErroBox "Não existe Pedido carregado no momento.", _
                     "Carregue o Pedido que deseja Cancelar.", _
                     "Cancelar cancelada..."
           GoTo GoSToExclude
        End If
        If txtFatura.Text = vbNullString Then
                S_ErroBox "Contrato não foi faturado ainda.  ", _
                          "Verifique o Status do Contrato.", _
                          "Validação de Campo..."
                 Exit Sub
         End If
        
        
        If MsgBox("Deseja realmente Cancelar esta Fatura?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Cancelamento de Fatura...") = vbNo Then GoTo GoSToExclude
                            FaturaCancelada = txtFatura.Text
                            DataFaturaCancelada = txtDataFatura.Text
                           'Cancelando no financeiro
                            If FrameFatura.Caption = "Fatura Unificada" Then
                                    FaturaUnificada = True
                                    IDFaturaUnificadaCancelada = IDFaturaUnificada
                                    CnnConexao.Execute "Update Financeiro_Financas " & _
                                                       "Set FlagCancelado=True " & _
                                                       ", LoginExclusao = '" & NomeUsuario & "'" & _
                                                       ", DataExclusao = '" & Date & "'" & _
                                                       "Where NotaFiscal = '" & txtFatura.Text & "'"
                            Else
                                    FaturaUnificada = False
                                    CnnConexao.Execute "Update Financeiro_Financas " & _
                                                       "Set FlagCancelado=True " & _
                                                       ", LoginExclusao = '" & NomeUsuario & "'" & _
                                                       ", DataExclusao = '" & Date & "'" & _
                                                       "Where ID_Pedido = " & vrtIDOrcamento.Text
                            End If
                           
                           CnnConexao.Execute "Update Vendas_Orcamentos " & _
                                               "Set NumeroFatura = Null " & _
                                               ",   DataFatura = Null " & _
                                               ",   FlagFaturaUnificada = False " & _
                                               ",   ID_FaturaUnificada = 0 " & _
                                               "    Where NumeroFatura = '" & txtFatura.Text & "'"

                            MsgBox "Cancelamento de Fatura concluido com sucesso." & vbCrLf & "A Fatura Cancelada será impressa a seguir.", vbExclamation, "Cancelamento!"
                            Set rstOrcamento = CreateObject("ADODB.RecordSet")
                            Set rstOrcamento.ActiveConnection = CnnConexao
                                rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
                                  
                           'inclui a nota cancelada no arquivo de Notas Canceladas
                           txtAutomatico.Text = LabelCodigo.Caption
                           FrameCancelamento.Visible = False
                           
                           SImprimirFaturaCancelada
                           
GoSToExclude:
             S_EndOFMessage
End Sub
Private Sub SToCancelaPedido()
        
        On Error GoTo GoSToExclude

        If Trim(vrtIDOrcamento.Text) = vbNullString Then
           S_ErroBox "Não existe Pedido carregado no momento.", _
                     "Carregue o Pedido que deseja Cancelar.", _
                     "Cancelar cancelada..."
           GoTo GoSToExclude
        End If
        If (vrtSituacao.Text = "CANCELADO" Or vrtSituacao.Text = "ENCERRADO") And EmpresaCNPJ <> "16.966.119/0001-53" Then
                S_ErroBox "Contrato já Encerrado ou Cancelado. Não pode ser Cancelado. ", _
                          "Verifique o Status do Contrato.", _
                          "Validação de Campo..."
                 Exit Sub
         End If
        SituacaoAnterior = vrtSituacao.Text
        
        If MsgBox("Deseja realmente Cancelar este Pedido?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

         S_Message "Excluindo registro..."
                   With rstOrcamento
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_Orcamento=" & vrtIDOrcamento.Text
                        If Not .EOF Then
                           !Situacao = "CANCELADO"
                           !FlagCancelado = True
                          '!FlagExclusao = True
                           !LoginExclusao = pUsuarioLogado
                           !DataExclusao = Date
                           !HoraExclusao = time
                           .Update
                           .Requery

                           'Cancelando no financeiro
                            CnnConexao.Execute "Update Financeiro_Financas " & _
                                               "Set FlagCancelado=True " & _
                                               "Where ID_Pedido = " & vrtIDOrcamento.Text

                           If SituacaoAnterior <> "ENCERRADO" Then
                                  CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio " & _
                                                     "Set Vendas_CadastroProdutosPatrimonio.ID_cliente = 0 " & _
                                                     ",Contrato = Null " & _
                                                     ",ID_Pedido = 0 " & _
                                                     ",ID_Obra = 0 " & _
                                                     "Where Vendas_CadastroProdutosPatrimonio.ID_Pedido =" & vrtIDOrcamento.Text
                                                     
                                  'Refaz a liberação dos equipamentos pela grade
                                   With MSHFlexGridOrcamento
                                     For CountDetalhes = 1 To .Rows - 1
                                             If .TextMatrix(CountDetalhes, 0) <> "" And .TextMatrix(CountDetalhes, 3) <> "" Then
                                                  CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio " & _
                                                                     "Set Vendas_CadastroProdutosPatrimonio.ID_cliente = 0 " & _
                                                                     ",Contrato = Null " & _
                                                                     ",ID_Pedido = 0 " & _
                                                                     ",ID_Obra = 0 " & _
                                                                      "Where Vendas_CadastroProdutosPatrimonio.Patrimonio = '" & .TextMatrix(CountDetalhes, 3) & "'"
                                                 
                                             End If
                                     Next
                                   End With
                            End If
                            MsgBox "Cancelamento concluido com sucesso.", vbExclamation, "Cancelamento!"
                                  
                            FrameCancelamento.Visible = False
                                  
                            txtAutomatico.Text = LabelCodigo.Caption
                         End If
                    End With

GoSToExclude:
             S_EndOFMessage
End Sub

Private Sub SToSearch()
       If WhereIm Then
                With ToolsSensitiveSearchCadastros
                     .PassVarWhoForm = Me.Name
                     If WhereIm And Not WhereAcessorios Then
                            .PassVarWhoField = "Equipamentos"
                     Else
                            .PassVarWhoField = "Acessorios"
                     End If
                     .Show
                End With
        Else
               With ToolsSensitiveSearchPedidos
                    .PassVarWhoForm = Me.Name
                    .Show
               End With
        End If
        S_EndOFMessage
End Sub

Private Sub SToReport()
          Dim WhatReport As String
          
          If vrtIDOrcamento.Text = vbNullString Then Exit Sub

          S_Message "Verificando existencia da estrutura do relatório"
          WhatReport = IniPathStructureReport & "rptVendasPedidos.rpt"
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

          Set pCrystalReport = pCrystalApplication.OpenReport(WhatReport)
          
          Set pCrystalSubReport = pCrystalReport.OpenSubreport("SubEquipamentos")
          For Each pCrystalDatabaseTable In pCrystalSubReport.Database.Tables
              pCrystalDatabaseTable.Location = IniPathDataBase
          Next
              
          Set pCrystalSubReport = pCrystalReport.OpenSubreport("SubReportAcessorios.rpt")
          For Each pCrystalDatabaseTable In pCrystalSubReport.Database.Tables
              pCrystalDatabaseTable.Location = IniPathDataBase
          Next

          S_ImpPreview

          S_Message "Carregando View do Relatório..."
          pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                  " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text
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

         With rstOrcamento
                If .RecordCount = 0 Then GoTo GoSToLoad

                S_Message "Cabeça do Orcamento..."
                        If NomeUsuario = "HIBRIDUS" Then
                            mcroundbuttonMenu(26).Visible = True
                        Else
                             mcroundbuttonMenu(26).Visible = False 'True  'False
                        End If
                        IDObra = !ID_Obra
                        IDCliente = !ID_Cliente
                        LabelCodigo.Caption = F_Zero(CStr(!ID_Orcamento), 5)
                        vrtSituacao.Text = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                        vrtIDOrcamento.Text = !ID_Orcamento
                        IDOrcamento = !ID_Orcamento
                        IDFaturaUnificada = IIf(IsNull(!ID_FaturaUnificada), 0, !ID_FaturaUnificada)
                        ComboCliente.id = IIf(IsNull(!ID_Cliente), 0, !ID_Cliente)
                        ComboVendedor.id = IIf(IsNull(!ID_Vendedor), 0, !ID_Vendedor)
                        
                        txtEndereço.Text = IIf(IsNull(ComboCliente.Column(3)), vbNullString, ComboCliente.Column(3))
                        txtNumero.Text = IIf(IsNull(ComboCliente.Column(10)), vbNullString, ComboCliente.Column(10))
                        txtBairro.Text = IIf(IsNull(ComboCliente.Column(4)), vbNullString, ComboCliente.Column(4))
                        txtCidade.Text = IIf(IsNull(ComboCliente.Column(5)), vbNullString, ComboCliente.Column(5))
                        txtEstado.Text = IIf(IsNull(ComboCliente.Column(6)), vbNullString, ComboCliente.Column(6))
                        comboObra.id = IIf(IsNull(!ID_Obra), 0, !ID_Obra)
                        txtDataFatura.Text = IIf(IsNull(!VencimentoFatura), vbNullString, !VencimentoFatura)
                        txtFatura.Text = IIf(IsNull(!NumeroFatura), vbNullString, !NumeroFatura)
                        TxtNotaFiscal.Text = IIf(IsNull(!NotaFiscal), vbNullString, !NotaFiscal)
                        txtDataNotaFiscal.Text = IIf(IsNull(!DataNota), vbNullString, !DataNota)
                        txtCondicoesPagamento.Text = IIf(IsNull(!CondicoesPagamento), vbNullString, !CondicoesPagamento)
                        ComboFormaPagamento.id = IIf(IsNull(!ID_FormaPagamento), 0, !ID_FormaPagamento)
                        ComboTransportadora.id = IIf(IsNull(!ID_Transportadora), 0, !ID_Transportadora)
                        ComboVendedor.id = IIf(IsNull(!ID_Vendedor), 0, !ID_Vendedor)
                        ComboSubGrupo.id = IIf(IsNull(!ID_SubGrupo), 0, !ID_SubGrupo)
                        ComboBanco.id = IIf(IsNull(!ID_Banco), 0, !ID_Banco)
                        ComboNaturezaOperacao.id = IIf(IsNull(!ID_NaturezaOperação), 0, !ID_NaturezaOperação)
                        txtContrato.Text = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                        txtSubContrato.Text = IIf(IsNull(!subcontrato), vbNullString, !subcontrato)
                        actDataInicioContrato.Text = IIf(IsNull(!DataInicioContrato), vbNullString, !DataInicioContrato)
                        If Not IsNull(!Horario) Then MaskHorario.Text = !Horario
                        txtDiasContrato.Text = IIf(IsNull(!DiasContrato), vbNullString, !DiasContrato)
                        txtVencimentoLocacao.Text = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
                        txtObservação.Text = IIf(IsNull(!Observacao), vbNullString, !Observacao)
                        txtSubLocação.Text = IIf(IsNull(!SubLocacao), vbNullString, !SubLocacao)
                        SCondicaoDePagamento
                        If Not IsNull(!Elaborado) Then vrtElaborado.Text = !Elaborado
                        If Not IsNull(!TotalEquipamento) Then LabelTotalEquipamento.Caption = Format(!TotalEquipamento, cMaskCurrency)
                        If Not IsNull(!TotalAcessorios) Then LabelTotalAcessorio.Caption = Format(!TotalAcessorios, cMaskCurrency)
                        If Not IsNull(!ValorDesconto) Then LabelTotalDesconto.Caption = Format(!ValorDesconto, cMaskCurrency)
                        If Not IsNull(!ValorDesconto) Then txtValorDesconto.Text = Format(!ValorDesconto, cMaskCurrency)
                        If Not IsNull(!TotalOrcamento) Then LabelTotalOrcamento.Caption = Format(!TotalOrcamento, cMaskCurrency)
                        If Not IsNull(!TotalOrcamento) Then ValorAtual = Format(!TotalOrcamento, cMaskCurrency)
                        
                        If Not IsNull(!DataEntrega) Then ActDataEntrega.Text = !DataEntrega
                        If Not IsNull(!ValorFrete) Then txtValorFrete.Text = Format(!ValorFrete, cMaskCurrency)
                        If Not IsNull(!ValorSeguro) Then txtValorSeguro.Text = Format(!ValorSeguro, cMaskCurrency)
                        If Not IsNull(!PedidoCliente) Then txtPedidoCliente.Text = !PedidoCliente
                        If Not IsNull(!Comprador) Then txtComprador.Text = !Comprador
                        If Not IsNull(!LocalEntrega) Then txtLocalEntrega.Text = !LocalEntrega
                        If Not IsNull(!ObservacaoFatura) Then txtObservacaoFatura.Text = !ObservacaoFatura
                        If Not IsNull(!DataCadastro) Then LabelOrcamento(8).Caption = !DataCadastro
                        If Not IsNull(!ID_NaturezaOperação) Then ComboNaturezaOperacao.id = !ID_NaturezaOperação
                        If Not IsNull(!FlagDescricaoUnicaFatura) Then FlagDescricaoUnicaFatura = !FlagDescricaoUnicaFatura
                        If Not IsNull(!DescricaoUnicaFatura) Then txtDescricaoFatura.Text = !DescricaoUnicaFatura
                        If Not IsNull(!FlagTipoFatura) Then TipoGerarFatura = !FlagTipoFatura
                        If Not IsNull(!NossoNumero) Then
                            FrameNossoNumero.Visible = True
                            txtNossoNumero.Text = !NossoNumero
                        End If
                        LlbDiaFaturamento.Caption = IIf(IsNull(ComboCliente.Column(11)), vbNullString, ComboCliente.Column(11))
                        
                         
                        If TxtNotaFiscal.Text = "0" Then TxtNotaFiscal.Text = vbNullString
                        If txtFatura.Text = "0" Then txtFatura.Text = vbNullString
                        If !FlagFaturaUnificada Then
                           FrameFatura.Caption = "Fatura Unificada"
                        Else
                           FrameFatura.Caption = "Fatura"
                        End If
                        'If NomeUsuario = "HIBRIDUS" Then
                            If Len(Trim(txtFatura.Text)) > 0 Then mcroundbuttonMenu(26).Visible = True   'False
                        'End If
                        If Not IsNull(!DataEncerramento) Then
                              LblEncerrado.Visible = True
                              LblDataEncerrado.Visible = True
                              LblEncerradoPor.Visible = True
                              LblDataEncerrado.Caption = !DataEncerramento
                              LblEncerradoPor.Caption = IIf(IsNull(!EncerradoPor), "", !EncerradoPor)
                              mcroundbuttonMenu(26).Visible = False
                              mcroundbuttonMenu(10).Enabled = False
                        Else
                              LblEncerrado.Visible = False
                              LblDataEncerrado.Visible = False
                              LblDataEncerrado.Caption = vbNullString
                              mcroundbuttonMenu(10).Enabled = True
                        End If
                        If Len(Trim(txtFatura.Text)) > 0 Then
                           mcroundbuttonMenu(13).Enabled = False
                        Else
                           mcroundbuttonMenu(13).Enabled = True
                        End If
                        
         End With
         ScomboObra
         comboObra.id = rstOrcamento!ID_Obra

         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command
         
         SGradeTitulo
         
         Set cmdEquipamentos.ActiveConnection = CnnConexao
             cmdEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstEquipamentos = cmdEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   
                   Do While Not .EOF
                       If !ID_Equipamento > 0 Then
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 0) = !ID_Equipamento
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 3) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 4) = IIf(IsNull(!UnidadeMedida), vbNullString, !UnidadeMedida)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 5) = Format(IIf(IsNull(!Preco), 0, !Preco), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 6) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 7) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 8) = Format(IIf(IsNull(!Desconto), 0, !Desconto), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 9) = Format(IIf(IsNull(!Total), 0, !Total), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 10) = IIf(IsNull(!ID_Requisicao), vbNullString, !ID_Requisicao)
                            If !QuantidadeDevolvida > 0 Then
                                  MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 11) = IIf(IsNull(!QuantidadeDevolvida), vbNullString, !QuantidadeDevolvida)
                                  LblEquipamentosDevolvidos.Visible = True
                                  lblCorDevolvida.Visible = True
                                  lblCorDevolvida.BackColor = &HFF&
                            End If
                            If Not IsNull(!DataDevolucao) Then MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 12) = IIf(IsNull(!DataDevolucao), vbNullString, !DataDevolucao)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 13) = IIf(!FlagDevolvido, 1, 0)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 14) = !ID_OrcamentoEquipamento
                            If !QuantidadeDevolvida > 0 Then
                                S_AlteraCorGrid MSHFlexGridOrcamento.Rows - 1, MSHFlexGridOrcamento
                            Else
                                S_FlexGridColor MSHFlexGridOrcamento
                            End If
                            MSHFlexGridOrcamento.AddItem vbNullString
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With

         Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
         Dim rstAcessorios As New ADODB.Recordset
         Dim CmdAcessorios As New ADODB.Command
         
         Set CmdAcessorios.ActiveConnection = CnnConexao
             CmdAcessorios.CommandText = "SPVendas_ReturnPedidosAcessorios"
         Set rstAcessorios = CmdAcessorios.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstAcessorios
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Do While Not .EOF
                          If Not IsNull(!ID_Acessorio) Then
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 0) = !ID_Acessorio
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 4) = IIf(IsNull(!quantidade), 1, !quantidade)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 5) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 6) = Format(IIf(IsNull(!Desconto), 0, !Desconto), cMaskCurrency)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 7) = Format(IIf(IsNull(!Total), 0, !Total), cMaskCurrency)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 8) = IIf(IsNull(!ID_Requisicao), 0, !ID_Requisicao)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 9) = Format(IIf(IsNull(!ValorReposicao), 0, !ValorReposicao), cMaskCurrency)
                                If !QuantidadeDevolvida > 0 Then
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 10) = IIf(IsNull(!QuantidadeDevolvida), Null, !QuantidadeDevolvida)
                                Else
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 10) = 0
                                End If
                                If !DataDevolucao <> Null Then MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 11) = IIf(IsNull(!DataDevolucao), Null, !DataDevolucao)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 12) = IIf(!FlagDevolvido, 1, 0)
                               S_FlexGridColor MSHFlexGridAcessorios
                                MSHFlexGridAcessorios.AddItem vbNullString
                           End If
                          .MoveNext
                 Loop
              End If
              .Close
              Set rstAcessorios = Nothing
              Set CmdAcessorios = Nothing
         End With

         SCalculoTotalNaGrade
         StoLoadContratos
         
         Rem *** CARREGANDO DADOS DA FATURA ***
         Dim rstFaturas As New ADODB.Recordset
         Dim cmdFaturas As New ADODB.Command
         
         If FrameFatura.Caption = "Fatura Unificada" Then
                Set cmdFaturas.ActiveConnection = CnnConexao
                    cmdFaturas.CommandText = "SPVendas_ReturnOrcamentosFaturasUnificadas"
                Set rstFaturas = cmdFaturas.Execute(, Array(EmpresaID, txtFatura.Text), adCmdStoredProc)
        Else
                Set cmdFaturas.ActiveConnection = CnnConexao
                    cmdFaturas.CommandText = "SPVendas_ReturnOrcamentosFaturas"
                Set rstFaturas = cmdFaturas.Execute(, Array(EmpresaID, vrtIDOrcamento.Text), adCmdStoredProc)
        End If
        With rstFaturas
             SGradeCondicoesPagamento
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                 Do While Not .EOF
                         MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 0) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                         MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                         If Not IsNull(!DataVencimento) Then MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 2) = IIf(IsNull(!DataVencimento), vbNullString, F_Week(!DataVencimento, IniToShowExtenseDate))
                         MSHFlexGridPagamento.AddItem vbNullString
                         If InStr(txtCondicoesPagamento.Text, "/") Then
                             .MoveNext
                         Else
                             Exit Do
                         End If
                 Loop
             Else
                   MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 0) = Format(IIf(IsNull(rstOrcamento!TotalOrcamento), 0, rstOrcamento!TotalOrcamento), cMaskCurrency)
                   MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 1) = IIf(IsNull(rstOrcamento!VencimentoFatura), vbNullString, rstOrcamento!VencimentoFatura)
                   If Not IsNull(rstOrcamento!VencimentoFatura) Then MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 2) = IIf(IsNull(rstOrcamento!VencimentoFatura), vbNullString, F_Week(rstOrcamento!VencimentoFatura, IniToShowExtenseDate))
                        
             End If
             .Close
             Set rstAcessorios = Nothing
             Set CmdAcessorios = Nothing
        End With
        If txtFatura.Text <> "" Then
                'Verifica no Financeiro se a Fatura foi paga
                 Set cmdFaturas.ActiveConnection = CnnConexao
                     cmdFaturas.CommandText = "SP_ReturnStatusFinanceiro"
                 Set rstFaturas = cmdFaturas.Execute(, Int(vrtIDOrcamento.Text), adCmdStoredProc)
                 With rstFaturas
                      If Not .EOF Then
                            If !FlagStatus Then
                                txtFatura.BackColor = vbGreen
                                txtDataFatura.BackColor = vbGreen
                                 FrameFatura.Caption = "Fatura Recebida"
                            Else
                                 txtFatura.BackColor = vbRed
                                 txtDataFatura.BackColor = vbRed
                                 FrameFatura.Caption = "Fatura A Receber"
                            End If
                      Else
                            FrameFatura.Caption = "Fatura"
                            txtFatura.BackColor = &HE0E0E0
                            txtDataFatura.BackColor = &HE0E0E0
                      End If
                 End With
                 rstFaturas.Close
                 Set rstFaturas = Nothing
                 Set cmdFaturas = Nothing
        End If
        ComboCliente.Enabled = False
        ComboVendedor.SetFocus

GoSToLoad:
         S_EndOFMessage
     
End Sub
Private Sub StoLoadContratos()

       If txtContrato.Text <> vbNullString Then
           Dim rstUltimosOrcamentos As New ADODB.Recordset
           Dim cmdUltimosOrcamentos As New ADODB.Command
           Dim Contador As Integer
           
           Set cmdUltimosOrcamentos.ActiveConnection = CnnConexao
               cmdUltimosOrcamentos.CommandText = "SPVendas_ReturnUltimosOrcamentosPorContrato"
           Set rstUltimosOrcamentos = cmdUltimosOrcamentos.Execute(, Array(txtContrato.Text, EmpresaID), adCmdStoredProc)
           With rstUltimosOrcamentos
                SGradeUltimosPedidos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            MSHFlexGridUltimosOrcamentos.Row = MSHFlexGridUltimosOrcamentos.Rows - 1
                            MSHFlexGridUltimosOrcamentos.Col = 1: MSHFlexGridUltimosOrcamentos.Text = F_Zero(CStr(rstUltimosOrcamentos!ID_Orcamento), 5)
                            MSHFlexGridUltimosOrcamentos.Col = 2: MSHFlexGridUltimosOrcamentos.Text = IIf(IsNull(rstUltimosOrcamentos!DataCadastro), vbNullString, rstUltimosOrcamentos!DataCadastro)
                            MSHFlexGridUltimosOrcamentos.AddItem vbNullString

                            .MoveNext
                            Contador = Contador + 1
                            If Contador >= 21 Then Exit Do
                    Loop
                 End If
                 .Close
                 Set rstUltimosOrcamentos = Nothing
                 Set cmdUltimosOrcamentos = Nothing
           End With
        End If

End Sub

Private Sub SToSave(Silent As Boolean)
        On Error GoTo errGoSToSave
        Dim DataExpirar As Date
        
        If vrtSituacao.Text = "CANCELADO" Then
                MsgBox "Este Pedido teve o contrato Encerrado ou Cancelado." & vbCrLf & vbCrLf & "Não pode ser mais alterado.", vbCritical, "Verificação de Dados"
                Exit Sub
        End If
        
        Dim CountDetalhes As Integer
        Dim InclusaoOrcamento As Boolean
        
        S_Message "Consistencia dos dados..."
                 If Not FOrcamento("Cliente") Then GoTo GoSToSave
                 If Not FOrcamento("Obra") Then GoTo GoSToSave
                 If Not FOrcamento("VencimentoLocacao") Then GoTo GoSToSave
                 If Not FOrcamento("Estoque") Then GoTo GoSToSave
                 If Not FOrcamento("NF") Then GoTo GoSToSave
                 If txtContrato.Text = "" Then
                      'Verifica se o cliente está bloqueado
                      SVerificaClienteBloqueado
                      If FlagClienteBloqueado Then Exit Sub
                 End If
'                If txtFatura.Text <> "" And LabelTotalOrcamento.Caption <> ValorAtual Then
'                       MsgBox "Contrato Faturado não pode ter seu valor alterado. Se precisar cancelar a Fatura e gere uma nova.", vbExclamation + vbOKOnly, "Consistencia de Dados"
'                       Exit Sub
'
'                End If
                 StoAbrirTabelasAuxiliares
                 
                 SCalculoTotalNaGrade
                 
                 DataExpirar = DateAdd("d", 5, DataDemo)
                 
                 'If Format(DataExpirar, "yyyy/mm/dd") < Format(actDataInicioContrato.Text, "yyyy/mm/dd") Then
                 '         MsgBox "Erro ao abrir arquivo de Pedidos. Chame o suporte tecnico.", vbExclamation + vbOKOnly, "Consistencia de Dados"
                 '         Exit Sub
                 'End If

        S_Message "Gravando"
                  With rstOrcamento
                       If Trim(vrtIDOrcamento.Text) = vbNullString Then
                          .AddNew
                          'GERAR TOKEN
                          SGerarNumeroContrato
                          !FlagFaturaUnificada = False
                          InclusaoOrcamento = True
                       Else
                          .Find "ID_Orcamento=" & vrtIDOrcamento.Text
                          If Not .EOF Then
                             If Not Silent Then
                                    If MsgBox("Pedido já Cadastrado!" & vbCrLf & _
                                       "Deseja realmente ALTERAR?", _
                                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                       "Pedido de Alteração.") = vbNo Then GoTo GoSToSave
                                    End If
                              End If
                           End If
                           If txtContrato.Text = "" Or txtSubContrato.Text = "" Then
                               MsgBox "Contrato ou Versão do Contrato não pode ficar em branco.", vbExclamation + vbOKOnly, "Consistencia de Dados"
                               Exit Sub
                           End If
                           InclusaoOrcamento = False
                           
                           CnnConexao.BeginTrans
                           Rem *** GRAVANDO CABEÇA DO ORÇAMENTO ***
                           !ID_Empresa = EmpresaID
                           !ID_Cliente = ComboCliente.id
                           !ID_Obra = comboObra.id
                           !Elaborado = pUsuarioLogado
                           !Situacao = vrtSituacao.Text
                           !CondicoesPagamento = txtCondicoesPagamento.Text
                           !ID_Banco = ComboBanco.id
                           !ID_Vendedor = ComboVendedor.id
                           !Contrato = IIf(Trim(txtContrato.Text) = vbNullString, Null, txtContrato.Text)
                           !subcontrato = IIf(Trim(txtSubContrato.Text) = vbNullString, Null, F_Zero(txtSubContrato.Text, 2))
                           !DataInicioContrato = IIf(Trim(actDataInicioContrato.Text) = vbNullString, Null, actDataInicioContrato.Text)
                           !Horario = IIf(Trim(MaskHorario.Text) = vbNullString, Null, MaskHorario.Text)
                           !DiasContrato = IIf(Trim(txtDiasContrato.Text) = vbNullString, Null, txtDiasContrato.Text)
                           !DataVencimentoLocacao = IIf(Trim(txtVencimentoLocacao.Text) = vbNullString, Null, txtVencimentoLocacao.Text)
                           !Observacao = IIf(Trim(txtObservação.Text) = vbNullString, Null, txtObservação.Text)
                           !SubLocacao = IIf(Trim(txtSubLocação.Text) = vbNullString, Null, txtSubLocação.Text)
                           !CondicoesPagamento = IIf(Trim(txtCondicoesPagamento.Text) = vbNullString, Null, txtCondicoesPagamento.Text)
                           !TotalEquipamento = CDbl(IIf(Trim(LabelTotalEquipamento.Caption) = vbNullString, "0", LabelTotalEquipamento.Caption))
                           !TotalAcessorios = CDbl(IIf(Trim(LabelTotalAcessorio.Caption) = vbNullString, "0", LabelTotalAcessorio.Caption))
                           !TotalOrcamento = CDbl(IIf(Trim(LabelTotalOrcamento.Caption) = vbNullString, "0", LabelTotalOrcamento.Caption))
                           !TotalSubLocacao = CDbl(TotalSubLocado)
                           !FretePorConta = OptFrete(0).Value
                           !DataEntrega = IIf(Trim(ActDataEntrega.Text) = vbNullString, Null, ActDataEntrega.Text)
                           !ID_Transportadora = ComboTransportadora.id
                           !ID_NaturezaOperação = ComboNaturezaOperacao.id
                           !ID_SubGrupo = ComboSubGrupo.id
                           !ID_FormaPagamento = ComboFormaPagamento.id
                           !ValorFrete = CDbl(IIf(Trim(txtValorFrete.Text) = vbNullString, "0", txtValorFrete.Text))
                           !ValorSeguro = CDbl(IIf(Trim(txtValorSeguro.Text) = vbNullString, "0", txtValorSeguro.Text))
                           !ValorDesconto = CDbl(IIf(Trim(txtValorDesconto.Text) = vbNullString, "0", txtValorDesconto.Text))
                           !PedidoCliente = IIf(Trim(txtPedidoCliente.Text) = vbNullString, Null, txtPedidoCliente.Text)
                           !Comprador = IIf(Trim(txtComprador.Text) = vbNullString, Null, txtComprador.Text)
                           !ObservacaoFatura = IIf(Trim(txtObservacaoFatura.Text) = vbNullString, Null, txtObservacaoFatura.Text)
                           !LocalEntrega = IIf(Trim(txtLocalEntrega.Text) = vbNullString, Null, txtLocalEntrega.Text)
                           !NumeroFatura = IIf(Trim(txtFatura.Text) = vbNullString, Null, txtFatura.Text)
                          '!DataFatura = IIf(Trim(txtDataFatura.Text) = vbNullString, Null, txtDataFatura.Text)
                           !FlagDescricaoUnicaFatura = FlagDescricaoUnicaFatura
                           !DescricaoUnicaFatura = IIf(Trim(txtDescricaoFatura.Text) = vbNullString, Null, txtDescricaoFatura.Text)
                           !FlagTipoFatura = Trim(TipoGerarFatura)
                           If Trim(vrtIDOrcamento.Text) = vbNullString Then !ID_Situacao = 1
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                           If InclusaoOrcamento Then .Requery
                           
                           Let IDOrcamento = !ID_Orcamento
                           vrtIDOrcamento.Text = !ID_Orcamento
                       'End If
                     End With

                     Rem *** ITEM DO ORÇAMENTO **************************
                       Dim AxContrato As String
                       S_Message "Gravando os detalhes do Pedido"
                                With MSHFlexGridOrcamento
                                     For CountDetalhes = 1 To .Rows - 1
                                         'Se já existia o equipamento no pedido
                                         If Trim(.TextMatrix(CountDetalhes, 14)) <> vbNullString Then
                                             If .TextMatrix(CountDetalhes, 0) <> "" Then
                                                    rstOrcamentoEquipamento.MoveFirst
                                                    rstOrcamentoEquipamento.Find "ID_OrcamentoEquipamento = " & .TextMatrix(CountDetalhes, 14)
                                                    If Not rstOrcamentoEquipamento.EOF Then
                                                         rstOrcamentoEquipamento!ID_Orcamento = IDOrcamento
                                                         rstOrcamentoEquipamento!ID_Equipamento = .TextMatrix(CountDetalhes, 0)
                                                         rstOrcamentoEquipamento!Codigo = .TextMatrix(CountDetalhes, 1)
                                                         rstOrcamentoEquipamento!Descricao = IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2))
                                                         rstOrcamentoEquipamento!PATRIMONIO = IIf(Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString, Null, .TextMatrix(CountDetalhes, 3))
                                                         rstOrcamentoEquipamento!UnidadeMedida = IIf(Trim(.TextMatrix(CountDetalhes, 4)) = vbNullString, Null, .TextMatrix(CountDetalhes, 4))
                                                         rstOrcamentoEquipamento!Preco = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 5)) = vbNullString, "0", .TextMatrix(CountDetalhes, 5)))
                                                         rstOrcamentoEquipamento!Dias = IIf(Trim(txtDiasContrato.Text) = vbNullString, 0, txtDiasContrato.Text)
                                                         rstOrcamentoEquipamento!quantidade = .TextMatrix(CountDetalhes, 6)
                                                         rstOrcamentoEquipamento!Valor = CDbl(.TextMatrix(CountDetalhes, 7))
                                                         rstOrcamentoEquipamento!Desconto = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 8)) = vbNullString, "0", .TextMatrix(CountDetalhes, 8)))
                                                         rstOrcamentoEquipamento!Total = CDbl(.TextMatrix(CountDetalhes, 9))
                                                         rstOrcamentoEquipamento.Update
                                                         rstOrcamentoEquipamento.Requery
                                                   End If
                                               End If
                                             
                                                     Set cmdAtualizaPatrimonio.ActiveConnection = CnnConexao
                                                         cmdAtualizaPatrimonio.CommandText = "SPVendas_ReturnPatrimonioCliente"
                                                     Set rstAtualizaPatrimonio = cmdAtualizaPatrimonio.Execute(, Array(.TextMatrix(CountDetalhes, 0), .TextMatrix(CountDetalhes, 3)), adCmdStoredProc)
                                                     If rstAtualizaPatrimonio.RecordCount > 0 Then
                                                               Dim IDPedido As Long
                                                               If rstAtualizaPatrimonio!ID_Pedido <> vbNullString Then
                                                                     IDPedido = rstAtualizaPatrimonio!ID_Pedido
                                                                     If IDPedido = 0 Then
                                                                           AxContrato = txtContrato.Text & "/" & txtSubContrato.Text
                                                                           CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = " & ComboCliente.id & ", " & _
                                                                                              " ID_Obra = " & comboObra.id & ", " & _
                                                                                              " ID_Pedido = " & vrtIDOrcamento.Text & ", " & _
                                                                                              " Contrato = '" & AxContrato & "' " & _
                                                                                              " Where ID_Produto = " & .TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & .TextMatrix(CountDetalhes, 3) & "'"
                                                                    Else
                                                                           CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Obra = " & comboObra.id & _
                                                                                              " Where ID_Produto = " & .TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & .TextMatrix(CountDetalhes, 3) & "'"
                                              
                                                                           If Not Silent Then
                                                                                        'Verifica mais uma vez se há ID_obra com zero
                                                                                        Set cmdVerificaObraZero.ActiveConnection = CnnConexao
                                                                                             cmdVerificaObraZero.CommandText = "SP_ReturnPatrimoniosComObraZero"
                                                                                         Set rstVerificaObraZero = cmdVerificaObraZero.Execute(, , adCmdStoredProc)
                                                                                         If rstVerificaObraZero.RecordCount > 0 Then
                                                                                             rstVerificaObraZero.MoveFirst
                                                                                            Do While Not rstVerificaObraZero.EOF
                                                                                               CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Obra = " & rstVerificaObraZero!ObraPedido & _
                                                                                                                  " Where ID_Patrimonio = " & rstVerificaObraZero!ID_Patrimonio
                                                                                                rstVerificaObraZero.MoveNext
                                                                                            Loop
                                                                                            rstVerificaObraZero.Close
                                                                                            Set rstVerificaObraZero = Nothing
                                                                                         End If
                                                            
                                                             '                           'Verifica mais uma vez se há ID_Cliente com zero
                                                                                         Set cmdVerificaClienteZero.ActiveConnection = CnnConexao
                                                                                                cmdVerificaClienteZero.CommandText = "SP_ReturnPatrimoniosComClienteZero"
                                                                                         Set rstVerificaClienteZero = cmdVerificaClienteZero.Execute(, , adCmdStoredProc)
                                                                                         If rstVerificaClienteZero.RecordCount > 0 Then
                                                                                            rstVerificaClienteZero.MoveFirst
                                                                                            Do While Not rstVerificaClienteZero.EOF
                                                                                                     CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = " & rstVerificaClienteZero!ClientePedido & _
                                                                                                                         " Where ID_Patrimonio = " & rstVerificaClienteZero!ID_Patrimonio
                                                            
                                                                                                rstVerificaClienteZero.MoveNext
                                                                                            Loop
                                                                                            rstVerificaClienteZero.Close
                                                                                            Set rstVerificaClienteZero = Nothing
                                                                                         End If
                                                                           End If
                                                                     End If
                                                                 End If
                                                       End If
                                         
                                         Else
                                         
                                                If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                                     If Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString Then GoTo errGoSToSavePatrimonio
                                                     rstOrcamentoEquipamento.AddNew
                                                     rstOrcamentoEquipamento!ID_Empresa = EmpresaID
                                                     rstOrcamentoEquipamento!ID_Orcamento = IDOrcamento
                                                     rstOrcamentoEquipamento!ID_Equipamento = .TextMatrix(CountDetalhes, 0)
                                                     rstOrcamentoEquipamento!Codigo = .TextMatrix(CountDetalhes, 1)
                                                     rstOrcamentoEquipamento!Descricao = IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2))
                                                     rstOrcamentoEquipamento!PATRIMONIO = IIf(Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString, Null, .TextMatrix(CountDetalhes, 3))
                                                     rstOrcamentoEquipamento!UnidadeMedida = IIf(Trim(.TextMatrix(CountDetalhes, 4)) = vbNullString, Null, .TextMatrix(CountDetalhes, 4))
                                                     rstOrcamentoEquipamento!Preco = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 5)) = vbNullString, "0", .TextMatrix(CountDetalhes, 5)))
                                                     rstOrcamentoEquipamento!Dias = IIf(Trim(txtDiasContrato.Text) = vbNullString, 0, txtDiasContrato.Text)
                                                     rstOrcamentoEquipamento!quantidade = .TextMatrix(CountDetalhes, 6)
                                                     rstOrcamentoEquipamento!Valor = CDbl(.TextMatrix(CountDetalhes, 7))
                                                     rstOrcamentoEquipamento!Desconto = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 8)) = vbNullString, "0", .TextMatrix(CountDetalhes, 8)))
                                                     rstOrcamentoEquipamento!Total = CDbl(.TextMatrix(CountDetalhes, 9))
                                                     rstOrcamentoEquipamento!QuantidadeDevolvida = 0
                                                     If IsNull(rstOrcamentoEquipamento!DataCadastro) Then rstOrcamentoEquipamento!DataCadastro = Date
                                                     rstOrcamentoEquipamento.Update
                                                     rstOrcamentoEquipamento.Requery
                                                     TotalReposicao = TotalReposicao + (.TextMatrix(CountDetalhes, 6) * CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 5)) = vbNullString, "0", .TextMatrix(CountDetalhes, 5))))
                                                     
                                                   
                                               End If
                                                    
                                                      Set cmdAtualizaPatrimonio.ActiveConnection = CnnConexao
                                                           cmdAtualizaPatrimonio.CommandText = "SPVendas_ReturnPatrimonioCliente"
                                                      Set rstAtualizaPatrimonio = cmdAtualizaPatrimonio.Execute(, Array(.TextMatrix(CountDetalhes, 0), .TextMatrix(CountDetalhes, 3)), adCmdStoredProc)
                                                      If rstAtualizaPatrimonio.RecordCount > 0 Then
                                                               AxContrato = txtContrato.Text & "/" & txtSubContrato.Text
                                                               CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = " & ComboCliente.id & ", " & _
                                                                                  " ID_Obra = " & comboObra.id & ", " & _
                                                                                  " ID_Pedido = " & vrtIDOrcamento.Text & ", " & _
                                                                                  " Contrato = '" & AxContrato & "' " & _
                                                                                  " Where ID_Produto = " & .TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & .TextMatrix(CountDetalhes, 3) & "'"
                                                       End If
                                                       rstAtualizaPatrimonio.Close
                                                       Set rstAtualizaPatrimonio = Nothing
                                           End If
                                       Next
                                 End With

                        Rem *** ITEM - ACESSORIOS **************************
                        S_Message "Marcando para exclusao todos os itens"
                                  CnnConexao.Execute "Delete * from Vendas_OrcamentosAcessorios " & _
                                                     "Where Vendas_OrcamentosAcessorios.ID_Orcamento=" & IDOrcamento

                        S_Message "Gravando os detalhes do Pedido"
                                  Dim ValorReposicao As Double
                                  With MSHFlexGridAcessorios
                                       For CountDetalhes = 1 To .Rows - 1
                                           If Trim(.TextMatrix(CountDetalhes, 0)) <> vbNullString And Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString And Trim(.TextMatrix(CountDetalhes, 2)) <> vbNullString Then
                                              rstOrcamentoAcessorios.AddNew
                                              rstOrcamentoAcessorios!ID_Empresa = EmpresaID
                                              rstOrcamentoAcessorios!ID_Orcamento = IDOrcamento
                                              rstOrcamentoAcessorios!ID_Acessorio = .TextMatrix(CountDetalhes, 0)
                                              rstOrcamentoAcessorios!Codigo = IIf(Trim(.TextMatrix(CountDetalhes, 1)) = vbNullString, vbNullString, .TextMatrix(CountDetalhes, 1))
                                              rstOrcamentoAcessorios!Descricao = IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2))
                                              rstOrcamentoAcessorios!Unidade = IIf(Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString, Null, .TextMatrix(CountDetalhes, 3))
                                              rstOrcamentoAcessorios!quantidade = .TextMatrix(CountDetalhes, 4)
                                              rstOrcamentoAcessorios!Valor = CDbl(.TextMatrix(CountDetalhes, 5))
                                              rstOrcamentoAcessorios!Desconto = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 6)) = vbNullString, "0", .TextMatrix(CountDetalhes, 6)))
                                              rstOrcamentoAcessorios!Total = CDbl(.TextMatrix(CountDetalhes, 7))
                                              rstOrcamentoAcessorios!QuantidadeDevolvida = 0
                                              If IsNull(rstOrcamentoAcessorios!DataCadastro) Then rstOrcamentoAcessorios!DataCadastro = Date
                                              rstOrcamentoAcessorios.Update
                                              rstOrcamentoAcessorios.Requery
                                              ValorReposicao = IIf(.TextMatrix(CountDetalhes, 9) = "", 0, .TextMatrix(CountDetalhes, 9))
                                              TotalReposicao = TotalReposicao + (.TextMatrix(CountDetalhes, 4) * ValorReposicao)
                                           End If
                                        Next
                                  End With
                         Rem ***********************************************

                         'grava os dados da Fatura
                         CnnConexao.Execute "Delete * from Vendas_OrcamentosFaturas " & _
                                            "Where ID_orcamento = " & vrtIDOrcamento.Text
                                           
                         For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
                                If MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) <> vbNullString Then
                                   Let SqlView = "Insert Into Vendas_OrcamentosFaturas (ID_Empresa, ID_Orcamento, DataVencimento, Valor, DataCadastro) " & _
                                                     "Values " & _
                                                     "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) & "', " & Replace(Replace(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0), ".", ""), ",", ".") & ",'" & Date & "')"
                                   CnnConexao.Execute (SqlView)
                                   Dim axVencimentoFatura As String
                                   axVencimentoFatura = IIf(Trim(txtFatura.Text) = "", "", MSHFlexGridPagamento.TextMatrix(1, 1))
                                   'Atualiza no Pedido
                                   If axVencimentoFatura <> "" Then
                                                CnnConexao.Execute "Update Vendas_Orcamentos Set " & _
                                                            "NumeroFatura = '" & IIf(Trim(txtFatura.Text) = vbNullString, Null, txtFatura.Text) & "', " & _
                                                            "DataFatura = '" & Date & "', " & _
                                                            "VencimentoFatura = '" & axVencimentoFatura & "' " & _
                                                            "Where ID_Orcamento = " & vrtIDOrcamento.Text
                                   End If
                                End If
                         Next
                           
                         'Recalcula o Valor de Reposição
                         FCalculaTotalReposicaoEquipamentos
                         
                         CnnConexao.Execute "Update Vendas_Orcamentos Set TotalReposicao = " & Replace(Replace(TotalReposicao, ".", ""), ",", ".") & _
                                            " Where ID_Orcamento = " & IDOrcamento
                         
                         'Se o valor do Orçamento for Alterado - Alterar o Valor da Fatura e no Financeiro
                         Dim TotalConsistencia As Double
                         TotalConsistencia = rstOrcamento!TotalEquipamento + rstOrcamento!TotalAcessorios + rstOrcamento!ValorFrete + rstOrcamento!ValorSeguro - rstOrcamento!ValorDesconto
                         If Format(rstOrcamento!TotalOrcamento, cMaskCurrency) <> Format(TotalConsistencia, cMaskCurrency) Then
                            'MsgBox "EFETUANDO AJUSTE DE VALOR. VALOR TOTAL DIVERGENTE "
                             CnnConexao.Execute "Update Vendas_Orcamentos Set TotalOrcamento = " & Replace(Replace(TotalConsistencia, ".", ""), ",", ".") & _
                                                " Where ID_Orcamento = " & IDOrcamento
                         End If
                         
                         'Atualizar Sempre o Valor da Fatura e no Financeiro
                         If txtFatura.Text <> "" And EmpresaNome = "A. G Locação de Maquinas e Equipamentos Eireli. EPP" Then
                            If FrameFatura.Caption = "Fatura Unificada" Then
                                   'Atualiza o Valor do Contrato Na Fatura Unificada
                                   CnnConexao.Execute "Update Vendas_OrcamentosFaturasUnificadasContratos set " & _
                                                      " Valor = " & Replace(Replace(LabelTotalOrcamento.Caption, ".", ""), ",", ".") & _
                                                      " Where Contrato = '" & txtContrato.Text & "/" & txtSubContrato.Text & "'"
                            
                                   Dim rstContratosUnificados As New ADODB.Recordset
                                   Dim cmdContratosUnificados As New ADODB.Command
                                   Dim TotalFatura As Double
                                   Dim TotalDesconto As Double
                                   Dim TotalFrete As Double
                                   
                                   Set cmdContratosUnificados.ActiveConnection = CnnConexao
                                       cmdContratosUnificados.CommandText = "SPVendas_ReturnContratosFaturaUnificada"
                                   Set rstContratosUnificados = cmdContratosUnificados.Execute(, txtFatura.Text, adCmdStoredProc)
                                   If rstContratosUnificados.RecordCount > 0 Then
                                      rstContratosUnificados.MoveFirst
                                      Do While Not rstContratosUnificados.EOF
                                               TotalFatura = TotalFatura + rstContratosUnificados!Valor
                                               TotalDesconto = TotalDesconto + rstContratosUnificados!ValorDesconto
                                               TotalFrete = TotalFrete + rstContratosUnificados!ValorFrete
                                               rstContratosUnificados.MoveNext
                                       Loop
                                       rstContratosUnificados.Close
                                       Set rstContratosUnificados = Nothing
                                   End If
                                   CnnConexao.Execute "Update Vendas_OrcamentosFaturasUnificadas set " & _
                                                       "TotalFatura = " & Replace(Replace(TotalFatura, ".", ""), ",", ".") & ", " & _
                                                       "Parcela1 = " & Replace(Replace(TotalFatura, ".", ""), ",", ".") & ", " & _
                                                       "TotalFrete = " & Replace(Replace(TotalFrete, ".", ""), ",", ".") & ", " & _
                                                       "TotalDesconto = " & Replace(Replace(TotalDesconto, ".", ""), ",", ".") & _
                                                       " Where NumeroFatura = '" & txtFatura.Text & "'"
                            Else
                                    CnnConexao.Execute "Update Vendas_OrcamentosFaturas set Valor = " & Replace(Replace(LabelTotalOrcamento.Caption, ".", ""), ",", ".") & _
                                                       " Where ID_Orcamento = " & IDOrcamento
                            End If
                            CnnConexao.Execute "Update Financeiro_Financas set Valor = " & Replace(Replace(LabelTotalOrcamento.Caption, ".", ""), ",", ".") & _
                                               " Where ID_Pedido = " & vrtIDOrcamento.Text
                         End If
                         
                         CnnConexao.CommitTrans
                         If Not Silent Then MsgBox "Pedido Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                         rstOrcamento.Close
                         Set rstOrcamento = Nothing
               
                         Set rstOrcamento = CreateObject("ADODB.RecordSet")
                         Set rstOrcamento.ActiveConnection = CnnConexao
                             rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
                             
                         If FlagModuloMObile And Not Silent Then ExportarPedidos
                         If Not Silent Then txtAutomatico.Text = vrtIDOrcamento.Text

GoSToSave:
        S_EndOFMessage
        Exit Sub
errGoSToSavePatrimonio:
       MsgBox "Há Equipamentos na grade sem Patrimonio!", vbExclamation + vbOKOnly, "Consistência de Dados"
       'CnnConexao.RollbackTrans
       'Exit Sub
errGoSToSave:
         CnnConexao.RollbackTrans
         MsgBox "Ocorreu um erro ao gerar o Pedido. Verifique os dados digitados!", vbExclamation + vbOKOnly, "Consistência de Dados"
         rstOrcamento.Close
         Set rstOrcamento = CreateObject("ADODB.RecordSet")
         Set rstOrcamento.ActiveConnection = CnnConexao
             rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
             
         S_EndOFMessage
         
End Sub
Private Sub StoSaveBoleto()
        On Error GoTo ErrorSaveBoleto
        CnnConexao.Execute "Insert into Vendas_Boletos (ID_Empresa, ID_Integracao, ID_Orcamento, ID_Cliente, NossoNumero, DataVencimento, Valor, Situacao, DataCadastro ) " & _
                                                        "Values " & _
                                                        "(" & EmpresaID & ", '" & IDIntegracao & "', " & vrtIDOrcamento.Text & ", " & ComboCliente.id & ", '" & NossoNumero & "', '" & MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Row, 1) & "' , " & Replace(Replace(MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Row, 0), ".", ""), ",", ".") & ", 'REGISTRADO', '" & Date & "')"
        'Atualiza o Boleto no Contrato
        CnnConexao.Execute "Update Vendas_Orcamentos set " & _
                           "  Boleto =  '" & IDIntegracao & "'" & _
                           ", NossoNumero = '" & NossoNumero & "'" & _
                           " Where ID_Orcamento =  " & vrtIDOrcamento.Text
        'atualiza o Financeiro
        SqlView = "Update Financeiro_Financas set " & _
                  " ID_Integracao = '" & IDIntegracao & "'," & _
                  " NossoNumero = '" & NossoNumero & "'" & _
                  " Where NotaFiscal = '" & txtFatura.Text & "' and isnull(ID_Integracao)"
        CnnConexao.Execute SqlView
                           
        NossoNumero = NossoNumero + 1
        CnnConexao.Execute "Update Cadastro_Bancos set InicioNossoNumero = " & Str(NossoNumero) & " Where ID_Bancos = " & ComboBanco.id
        mcroundbuttonMenu(26).Visible = False
ErrorSaveBoleto:
End Sub
Private Sub SToAtualizaValores()

On Error GoTo ErroAtualizaValores

        'recalcula valores do Orçamento
        SCalculoTotalNaGrade
        
        With rstOrcamento
             If Trim(vrtIDOrcamento.Text) <> vbNullString Then
                   .Find "ID_Orcamento=" & vrtIDOrcamento.Text
                   If Not .EOF Then
                           
                           CnnConexao.BeginTrans
                           !ID_Empresa = EmpresaID
                           !ID_Cliente = ComboCliente.id
                           !ID_Obra = comboObra.id
                           !Elaborado = pUsuarioLogado
                           !Situacao = vrtSituacao.Text
                           !CondicoesPagamento = txtCondicoesPagamento.Text
                           !ID_Banco = ComboBanco.id
                           !ID_Vendedor = ComboVendedor.id
                           !Contrato = IIf(Trim(txtContrato.Text) = vbNullString, Null, txtContrato.Text)
                           !subcontrato = IIf(Trim(txtSubContrato.Text) = vbNullString, Null, F_Zero(txtSubContrato.Text, 2))
                           !DataInicioContrato = IIf(Trim(actDataInicioContrato.Text) = vbNullString, Null, actDataInicioContrato.Text)
                           !Horario = IIf(Trim(MaskHorario.Text) = vbNullString, Null, MaskHorario.Text)
                           !DiasContrato = IIf(Trim(txtDiasContrato.Text) = vbNullString, Null, txtDiasContrato.Text)
                           !DataVencimentoLocacao = IIf(Trim(txtVencimentoLocacao.Text) = vbNullString, Null, txtVencimentoLocacao.Text)
                           !Observacao = IIf(Trim(txtObservação.Text) = vbNullString, Null, txtObservação.Text)
                           !SubLocacao = IIf(Trim(txtSubLocação.Text) = vbNullString, Null, txtSubLocação.Text)
                           !CondicoesPagamento = IIf(Trim(txtCondicoesPagamento.Text) = vbNullString, Null, txtCondicoesPagamento.Text)
                           !TotalEquipamento = CDbl(IIf(Trim(LabelTotalEquipamento.Caption) = vbNullString, "0", LabelTotalEquipamento.Caption))
                           !TotalAcessorios = CDbl(IIf(Trim(LabelTotalAcessorio.Caption) = vbNullString, "0", LabelTotalAcessorio.Caption))
                           !TotalOrcamento = CDbl(IIf(Trim(LabelTotalOrcamento.Caption) = vbNullString, "0", LabelTotalOrcamento.Caption))
                           !TotalSubLocacao = CDbl(TotalSubLocado)
                           !FretePorConta = OptFrete(0).Value
                           !DataEntrega = IIf(Trim(ActDataEntrega.Text) = vbNullString, Null, ActDataEntrega.Text)
                           !ID_Transportadora = ComboTransportadora.id
                           !ID_NaturezaOperação = ComboNaturezaOperacao.id
                           !ID_SubGrupo = ComboSubGrupo.id
                           !ValorFrete = CDbl(IIf(Trim(txtValorFrete.Text) = vbNullString, "0", txtValorFrete.Text))
                           !ValorSeguro = CDbl(IIf(Trim(txtValorSeguro.Text) = vbNullString, "0", txtValorSeguro.Text))
                           !ValorDesconto = CDbl(IIf(Trim(txtValorDesconto.Text) = vbNullString, "0", txtValorDesconto.Text))
                           !PedidoCliente = IIf(Trim(txtPedidoCliente.Text) = vbNullString, Null, txtPedidoCliente.Text)
                           !Comprador = IIf(Trim(txtComprador.Text) = vbNullString, Null, txtComprador.Text)
                           !ObservacaoFatura = IIf(Trim(txtObservacaoFatura.Text) = vbNullString, Null, txtObservacaoFatura.Text)
                           !LocalEntrega = IIf(Trim(txtLocalEntrega.Text) = vbNullString, Null, txtLocalEntrega.Text)
                           !NumeroFatura = IIf(Trim(txtFatura.Text) = vbNullString, Null, txtFatura.Text)
                           '!DataFatura = IIf(Trim(txtDataFatura.Text) = vbNullString, Null, txtDataFatura.Text)
                           !FlagDescricaoUnicaFatura = FlagDescricaoUnicaFatura
                           !DescricaoUnicaFatura = IIf(Trim(txtDescricaoFatura.Text) = vbNullString, Null, txtDescricaoFatura.Text)
                           !FlagTipoFatura = Trim(TipoGerarFatura)
                           If Trim(vrtIDOrcamento.Text) = vbNullString Then !ID_Situacao = 1
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                           .Requery
                           CnnConexao.CommitTrans
                  End If
              End If
        End With
        Exit Sub

ErroAtualizaValores:
         CnnConexao.RollbackTrans
         MsgBox "Ocorreu um erro ao atualizar o Contrato. Verifique os dados digitados!", vbExclamation + vbOKOnly, "Consistência de Dados"
End Sub
Private Sub SToNew()
       
        On Error GoTo errGoSToNew

        Dim Controles As Control
        
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.id = 0
        Next
        MaskHorario.Mask = vbNullString: MaskHorario.Text = vbNullString: MaskHorario.Mask = cMaskTime
        IDCliente = 0
        TipoGerarFatura = 1
        IDFaturaUnificada = 0
        txtValorDesconto.Text = 0
        txtValorFrete.Text = 0
        txtValorSeguro.Text = 0
        ComboNaturezaOperacao.id = 1
        GerouFatura = False
        vrtSituacao.Text = "LOCAÇÃO"
        actDataInicioContrato.Text = Date
        LabelOrcamento(8).Caption = Date
        LabelCodigo.Caption = "00"
        LabelTotalEquipamento.Caption = "0,00"
        LabelTotalAcessorio.Caption = "0,00"
        LabelTotalFreteSeguro.Caption = "0,00"
        LabelTotalDesconto.Caption = "0,00"
        LabelTotalOrcamento.Caption = "0,00"
        LlbDiaFaturamento.Caption = vbNullString
        mcroundbuttonMenu(26).Visible = False
        LblEquipamentosDevolvidos.Visible = False
        lblCorDevolvida.Visible = False
        mcroundbuttonMenu(13).Enabled = True
        FlagClienteBloqueado = False
        LlbDiaFaturamento.Caption = vbNullString
        LblEquipamentosDevolvidos.Visible = False
        lblCorDevolvida.Visible = False
        FrameNossoNumero.Visible = False

        SGradeTitulo
        SGradeCondicoesPagamento
        ComboCliente.Enabled = True
        ComboCliente.SetFocus

errGoSToNew:
    S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub MSHFlexGridOrcamento_Click()
        S_ToMarkActiveCell MSHFlexGridOrcamento.Col, MSHFlexGridOrcamento.Row, MSHFlexGridOrcamento
        With MSHFlexGridOrcamento
             Select Case .Col
                    Case 3
                          If ComboPatrimonios.ListIndex > 1 Then
                               ComboPatrimonios.Visible = True
                               ComboPatrimonios.Top = .Top + (.CellTop - 10)
                               ComboPatrimonios.Left = .Left + (.CellLeft - 30)
                               ComboPatrimonios.Height = (.CellHeight)
                               ComboPatrimonios.Width = .CellWidth
                               ComboPatrimonios.SetFocus
                          End If
             End Select
          End With
End Sub

Private Sub MSHFlexGridOrcamento_DblClick()
        On Error GoTo ErrorDblClick
        
        Dim xExcluir As String
        If MSHFlexGridOrcamento.CellForeColor <> vbRed Then
                If vrtSituacao.Text = "CANCELADO" Or vrtSituacao.Text = "ENCERRADO" Then
                        S_ErroBox "Orçamento Encerrado ou Cancelado não pode excluir equipamentos", _
                                  "Equipamento não pode ser excluido.", _
                                  "Validação de Campo..."
                        Exit Sub
                End If
                If txtFatura.Text <> vbNullString Then
                        S_ErroBox "Orçamento Faturado não pode ser alterado.", _
                                  "Equipamento não pode ser excluido.", _
                                  "Validação de Campo..."
                        Exit Sub
                End If
        End If
        With MSHFlexGridOrcamento
             .Col = 1
             Let xExcluir = .Text
             .Col = 2
             Let xExcluir = xExcluir & " - " & .Text
             If Len(Trim(.Text)) = 0 Then
                MsgBox "Não há informações nesta linha. Escolha uma linha com dados para exluir.", vbCritical, "Verificação de Dados"
                Exit Sub
             End If
              .Col = 11
              If .TextMatrix(.Row, 13) = "" Then
                        If MsgBox(xExcluir & vbCrLf & vbCrLf & "Deseja Realmente EXCLUIR este Equipamento da Grade?" & vbCrLf & vbCrLf & "Atenção: Este equipamento ficará livre para Locação.", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridOrcamento
                        If Val(LabelCodigo.Caption) = 0 Then
                                Dim CountDetalhes As Integer
                                With MSHFlexGridOrcamento
                                     'For CountDetalhes = 1 To .Cols - 1
                                     '    .TextMatrix(.Row, CountDetalhes) = vbNullString
                                     'Next
                                     .RemoveItem .Row
                                End With
                        End If
                    
              Else
              
                        If .TextMatrix(.Row, 13) = 1 Then
                                          FrameDevolvido.Visible = True
                                          SGradeEquipamentoDevolvido
                                          MSHFlexGridDevolvido.TextMatrix(MSHFlexGridDevolvido.Row, 1) = .TextMatrix(.Row, 11)
                                          MSHFlexGridDevolvido.TextMatrix(MSHFlexGridDevolvido.Row, 2) = .TextMatrix(.Row, 12)
                        Else
                                           If MsgBox(xExcluir & vbCrLf & vbCrLf & "Deseja Realmente EXCLUIR este Equipamento da Grade?" & vbCrLf & vbCrLf & "Atenção: Este equipamento ficará livre para Locação.", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridOrcamento
                              
                                           S_Message "Excluido da grade..."
                                           
                                                  Set cmdPatrimonio.ActiveConnection = CnnConexao
                                                      cmdPatrimonio.CommandText = "SPVendas_ReturnPatrimonioPedido"
                                                  Set rstPatrimonio = cmdPatrimonio.Execute(, Array(.TextMatrix(.Row, 0), .TextMatrix(.Row, 3)), adCmdStoredProc)
                                                  If rstPatrimonio.RecordCount > 0 Then
                                                      If rstPatrimonio!ID_Cliente > 0 Then
                                                            CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set " & _
                                                                               " ID_Cliente = 0 , " & _
                                                                               " ID_Pedido = 0, " & _
                                                                               " ID_Obra = 0, " & _
                                                                               " Contrato = Null " & _
                                                                               " Where ID_Produto = " & .TextMatrix(.Row, 0) & " and Patrimonio = '" & .TextMatrix(.Row, 3) & "'"
                                                      
                                                      End If
                                                      
                                                  End If
                                                     
                                                  'remove a linha
                                                  If IDOrcamento = 0 Then
                                                         MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 0) = vbNullString
                                                         MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 1) = vbNullString
                                                         MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) = vbNullString
                                                         MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 3) = vbNullString
                                                         MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 4) = vbNullString
                                                         MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 5) = vbNullString
                                                         MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 6) = vbNullString
                                                         MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 7) = vbNullString
                                                         MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 8) = vbNullString
                                                         MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 9) = vbNullString
                              
                                                  Else
                                                      If .Row > 0 Then
                                                         CnnConexao.Execute "Delete from Vendas_OrcamentosEquipamento where ID_OrcamentoEquipamento = " & .TextMatrix(.Row, 14)
                                                         .RemoveItem .Row
                                                         .AddItem vbNullString
                                                      End If
                                                  End If
                                                  rstPatrimonio.Close
                                                  Set rstPatrimonio = Nothing
                      End If
                      SCalculoTotalNaGrade
                End If
        End With

GoMSHFlexGridOrcamento:
                        S_EndOFMessage
                        
ErrorDblClick:
                        S_EndOFMessage
End Sub

Private Sub MSHFlexGridOrcamento_KeyPress(KeyAscii As Integer)
       
          On Error GoTo errMshfDetalhesKeyPress
      
          Dim Axcont As Integer
          Dim CelulaAnterior As Integer
          Dim EquipaAnt As String
          Dim EquipamentoLancado As Boolean
          Dim QuantidadeXValor As Currency
          'Dim Cmd As New ADODB.Command

          With MSHFlexGridOrcamento
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 1 'Código
                                        If Trim(.Text) = "" Then
                                           With MSHFlexGridAcessorios
                                                .Col = 1: .SetFocus: Exit Sub
                                           End With
                                        Else
                                           Set cmdEquipamento.ActiveConnection = CnnConexao
                                               cmdEquipamento.CommandText = "SPVendas_ReturnEquipamentoOrcamento"
                                           Set rstEquipamento = cmdEquipamento.Execute(, Array(.TextMatrix(.Row, .Col), EmpresaID), adCmdStoredProc)
                                           If rstEquipamento.RecordCount > 0 Then
                                              .TextMatrix(.Row, 0) = rstEquipamento!ID_Produto
                                              .TextMatrix(.Row, 2) = IIf(IsNull(rstEquipamento!Descricao), vbNullString, rstEquipamento!Descricao)
                                              .TextMatrix(.Row, 4) = IIf(IsNull(rstEquipamento!UnidadeMedia), vbNullString, rstEquipamento!UnidadeMedia)
                                              If .TextMatrix(.Row, 6) = vbNullString Then .TextMatrix(.Row, 6) = vbNullString
                                              axControlarEstoque = IIf(IsNull(rstEquipamento!FlagControlarEstoque), False, rstEquipamento!FlagControlarEstoque)
                                              
                                              If EmpresaCNPJ <> "35.343.585/0001-27" Then
                                                  .Col = 3
                                              Else
                                                  .Col = 2
                                              End If
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           Else
                                              S_ErroBox "Equipamento não foi localizado", _
                                                        "Verifique se houve o cadastro deste equipamento.", _
                                                        "Validação de Campo..."
                                              .Col = 1:  .SetFocus
                                              .TextMatrix(.Row, 0) = vbNullString
                                              .TextMatrix(.Row, 1) = vbNullString
                                              .TextMatrix(.Row, 2) = vbNullString
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                              Exit Sub
                                           End If
                                           Set rstEquipamento = Nothing
                                           Set cmdEquipamento = Nothing
                                        End If
                                        
                                        EquipamentoLancado = False
                                        Let CelulaAnterior = .Row
                                        EquipaAnt = .TextMatrix(.Row, 1)
                                        For Axcont = 1 To .Rows - 2
                                           .Row = Axcont
                                           .Col = 1
                                           If .Text = EquipaAnt Then
                                                 EquipamentoLancado = True
                                           End If
                                        Next
                                        .Row = CelulaAnterior
                                         .Col = 3
                                       
                                       'se tiver apenas um Patrimonio carrega automaticamente
                                       Set cmdCarregaPatrimonio.ActiveConnection = CnnConexao
                                           cmdCarregaPatrimonio.CommandText = IIf(axControlarEstoque, "SPVendas_ReturnPatrimonioEquipamentoControlaEstoque", "SPVendas_ReturnPatrimonioEquipamento")
                                       Set rstCarregaPatrimonio = cmdCarregaPatrimonio.Execute(, .TextMatrix(.Row, 0), adCmdStoredProc)
                                       'If rstCarregaPatrimonio.RecordCount = 0 And Not axControlarEstoque Then
                                       If rstCarregaPatrimonio.RecordCount = 0 Then
                                           S_ErroBox "Este equipamento não tem patrimonio disponivel ou cadastrado", _
                                                     "Verifique o cadastro do Equipamento", _
                                                     "Validação de Campo..."
                                                     
                                           .Col = 1: .SetFocus
                                           .TextMatrix(.Row, 0) = vbNullString
                                           .TextMatrix(.Row, 1) = vbNullString
                                           .TextMatrix(.Row, 2) = vbNullString
                                           
                                           Exit Sub
                                       End If
                                       
                                       If axControlarEstoque Then
                                                     If Not IsNull(rstCarregaPatrimonio!PATRIMONIO) Then .TextMatrix(.Row, 3) = rstCarregaPatrimonio!PATRIMONIO
                                       Else
                                       
                                                    If rstCarregaPatrimonio.RecordCount = 1 Then
                                                         If Not IsNull(rstCarregaPatrimonio!PATRIMONIO) Then .TextMatrix(.Row, 3) = rstCarregaPatrimonio!PATRIMONIO
                                                    Else
                                                          'se tiver varios Patrimonios carrega combo
                                                         If rstCarregaPatrimonio.RecordCount > 1 Then
                                                   
                                                                  ComboPatrimonios.Visible = True
                                                                  rstCarregaPatrimonio.MoveLast: rstCarregaPatrimonio.MoveFirst
                                                                  ComboPatrimonios.DataArray = rstCarregaPatrimonio.GetRows(rstCarregaPatrimonio.RecordCount)
                                                                  rstCarregaPatrimonio.Close
                                                                  Set rstCarregaPatrimonio = Nothing
                                                                  Set cmdCarregaPatrimonio = Nothing
                                                                  
                                                                  ComboPatrimonios.Top = .Top + (.CellTop - 10)
                                                                  ComboPatrimonios.Left = .Left + (.CellLeft - 30)
                                                                  ComboPatrimonios.Height = (.CellHeight)
                                                                  ComboPatrimonios.Width = .CellWidth
                                                                  ComboPatrimonios.SetFocus
                                                         End If
                                                                                                 
                                                    End If
                                                     If EmpresaCNPJ <> "35.343.585/0001-27" Then
                                                           .Col = 3
                                                     Else
                                                           .Col = 2
                                                     End If
                                    End If
                                    Case 2 'Descricao
                                            .Col = 3
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 3 'Patrimonio
                                           If MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 14) <> "" Then
                                              .Col = 4
                                              Exit Sub
                                           End If
                                           On Error Resume Next
                                           
                                           If MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 0) <> "" Then
                                                    Set cmdPatrimonio.ActiveConnection = CnnConexao
                                                        cmdPatrimonio.CommandText = "SPVendas_ReturnPatrimonioPedido"
                                                    Set rstPatrimonio = cmdPatrimonio.Execute(, Array(.TextMatrix(.Row, 0), .TextMatrix(.Row, .Col)), adCmdStoredProc)
                                                    If rstPatrimonio.RecordCount > 0 Then
                                                        If rstPatrimonio!ID_Cliente > 0 And Not axControlarEstoque Then
                                                            S_ErroBox "O equipamento com este Patrimonio está locado no cliente " & rstPatrimonio!Cliente, _
                                                                      "Equipamento está locado.", _
                                                                      "Validação de Campo..."
                                                           .Col = 3: .SetFocus
                                                           rstPatrimonio.Close
                                                           Set rstPatrimonio = Nothing
                                                           Set cmdPatrimonio = Nothing
                                                           Exit Sub
                                                        End If
                                                    Else
                                                        S_ErroBox "Patrimonio não foi localizado", _
                                                                 "Verifique se houve o cadastro deste Patrimonio para este equipamento.", _
                                                                 "Validação de Campo..."
                                                       .Col = 3:  .SetFocus
                                                       S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                                       rstPatrimonio.Close
                                                       Set rstPatrimonio = Nothing
                                                       Set cmdPatrimonio = Nothing
                                                       Exit Sub
                                                    End If
                                                    If EmpresaCNPJ = "21.182.022/0001-90" Then
                                                            If MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) <> "" Then
                                                               If Not IsNull(rstPatrimonio!NotaFiscal) Then
                                                                     MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) = MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) & " " & IIf(IsNull(rstPatrimonio!NotaFiscal), vbNullString, rstPatrimonio!NotaFiscal)
                                                               End If
                                                               If Not IsNull(rstPatrimonio!Situacao) Then
                                                                      MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) = MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) & " " & IIf(IsNull(rstPatrimonio!Situacao), vbNullString, rstPatrimonio!Situacao)
                                                               End If
                                                            End If
                                                    End If
                                                    
                                           Else
                                                    Set cmdPatrimonio.ActiveConnection = CnnConexao
                                                        cmdPatrimonio.CommandText = "SPVendas_ReturnEquipamentoPeloPatrimonio"
                                                    Set rstPatrimonio = cmdPatrimonio.Execute(, Array(.TextMatrix(.Row, .Col)), adCmdStoredProc)
                                                    If rstPatrimonio.RecordCount > 0 Then
                                                        If rstPatrimonio!ID_Cliente > 0 And Not rstPatrimonio!FlagControlarEstoque Then
                                                            S_ErroBox "O equipamento com este Patrimonio está locado no cliente '", rstPatrimonio!Cliente & "'" & _
                                                                      "Equipamento está locado.", _
                                                                      "Validação de Campo..."
                                                           .Col = 3: .SetFocus
                                                            rstPatrimonio.Close
                                                            Set rstPatrimonio = Nothing
                                                            Set cmdPatrimonio = Nothing
                                                           Exit Sub
                                                        End If
                                                    
                                                    Else
                                                        
                                                        S_ErroBox "Patrimonio não foi localizado", _
                                                                 "Verifique se houve o cadastro deste Patrimonio para este equipamento.", _
                                                                 "Validação de Campo..."
                                                       .Col = 3:  .SetFocus
                                                       S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                                       rstPatrimonio.Close
                                                       Set rstPatrimonio = Nothing
                                                       Set cmdPatrimonio = Nothing
                                                       Exit Sub
                                                    End If
                                                    .TextMatrix(.Row, 0) = IIf(IsNull(rstPatrimonio!ID_Produto), 0, rstPatrimonio!ID_Produto)
                                                    .TextMatrix(.Row, 1) = IIf(IsNull(rstPatrimonio!Codigo), 0, rstPatrimonio!Codigo)
                                                    .TextMatrix(.Row, 2) = IIf(IsNull(rstPatrimonio!DescricaoResumida), vbNullString, rstPatrimonio!DescricaoResumida)
                                                    .TextMatrix(.Row, 4) = IIf(IsNull(rstPatrimonio!UnidadeMedida), vbNullString, rstPatrimonio!UnidadeMedida)
                                                    If EmpresaCNPJ = "21.182.022/0001-90" Then
                                                            If MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) <> "" Then
                                                             
                                                               If Not IsNull(rstPatrimonio!NotaFiscal) Then
                                                                     MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) = MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) & " " & IIf(IsNull(rstPatrimonio!NotaFiscal), vbNullString, rstPatrimonio!NotaFiscal)
                                                               End If
                                                               If Not IsNull(rstPatrimonio!Situacao) Then
                                                                      MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) = MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) & " " & IIf(IsNull(rstPatrimonio!Situacao), vbNullString, rstPatrimonio!Situacao)
                                                               End If
                                                               'MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) = MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 2) & " " & IIf(IsNull(rstPatrimonio!NotaFiscal), vbNullString, rstPatrimonio!NotaFiscal) & " " & IIf(IsNull(rstPatrimonio!Situacao), vbNullString, rstPatrimonio!Situacao)
                                                            End If
                                                    End If
                                                    
                                           End If
                                           .TextMatrix(.Row, 5) = Format(IIf(IsNull(rstPatrimonio!ValorVenda), 0, rstPatrimonio!ValorVenda), cMaskCurrency)
                                           .Col = 5
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           rstPatrimonio.Close
                                           Set rstPatrimonio = Nothing
                                           Set cmdPatrimonio = Nothing
                                    Case 4 'Unidade
                                          .Col = 5
                                    Case 5 'Vr Venda
                                           If Trim(.Text) = vbNullString Then .Text = 1
                                           .Col = 6
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 6 'Quantidade
                                           If Trim(.Text) = vbNullString Then .Text = 1
                                           QtdeEquipamento = .Text
                                           If Not EquipamentoLancado Then
                                               If Len(Trim(.TextMatrix(.Row, 0))) > 0 Then SAcessorios .TextMatrix(.Row, 0)
                                           End If
                                           QtdeEquipamento = 0
                                           If Trim(.Text) = vbNullString Then
                                              S_ErroBox "Não foi informado a quantidade locada.", _
                                                        "Informe quantidade locada.", _
                                                        "Validações de Campos"
                                              .Col = 5: .SetFocus
                                           Else
                                              If .TextMatrix(.Row, 7) = "" Or .TextMatrix(.Row, 7) = "0" Then
                                                 .TextMatrix(.Row, 7) = Format(FReturnValorFaixa(.TextMatrix(.Row, 0), IIf(Len(Trim(txtDiasContrato.Text)) = 0, 0, txtDiasContrato.Text)), cMaskCurrency)
                                              End If
                                              .Col = 7
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           End If
                                    
                                    Case 7 'Valor
                                           If Trim(.Text) = "" Then
                                              S_ErroBox "Não foi informado o valor para o Equipamento.", _
                                                        "Informe o valor para este Equipamento.", _
                                                        "Validação de Campos"
                                              Let FlagEquipamentoValor = True
                                              .Col = 7:  .SetFocus
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                            Else
                                               Let FlagEquipamentoValor = False
                                               .Text = Format(.Text, cMaskCurrency)
                                               .TextMatrix(.Row, 9) = Format((IIf(Trim(.TextMatrix(.Row, 6)) = vbNullString, 0, .TextMatrix(.Row, 6)) _
                                                                 * IIf(Trim(.TextMatrix(.Row, 7)) = vbNullString, 0, .TextMatrix(.Row, 7))) _
                                                                 - IIf(Trim(.TextMatrix(.Row, 8)) = vbNullString, 0, .TextMatrix(.Row, 8)), cMaskCurrency)
                                               .Col = 8:  .SetFocus
                                               S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                            End If
                                    Case 8 'SubLocado
                                           If Trim(.Text) = "" Then .Text = "0,00"
                                           If Trim(.Text) <> vbNullString Then
                                              .TextMatrix(.Row, 8) = Format(.TextMatrix(.Row, 8), cMaskCurrency)
                                           End If
                                           .Col = 9
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 9 'Total
                                           .TextMatrix(.Row, 9) = Format((IIf(Trim(.TextMatrix(.Row, 6)) = vbNullString, 0, .TextMatrix(.Row, 6)) _
                                                                 * IIf(Trim(.TextMatrix(.Row, 7)) = vbNullString, 0, .TextMatrix(.Row, 7))) _
                                                                 - IIf(Trim(.TextMatrix(.Row, 8)) = vbNullString, 0, .TextMatrix(.Row, 8)), cMaskCurrency)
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
                                If .Col = 1 Or .Col = 2 Or .Col = 3 Then
                                   If .Col = 1 And MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 14) <> vbNullString Then
                                                   S_ErroBox "O Equipamento não pode ser alterado depois do Pedido gravado." & vbCrLf & _
                                                             "Se deseja alterar o Equipamento, exclua-o no pedido lance o que deseja.", _
                                                             "Excluir a linha com o Equipamento.", _
                                                             "Validação de Campo..."
                                                  .Col = 1: .SetFocus
                                                  Exit Sub
                                   End If

                                   If .Col = 3 And MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 14) <> vbNullString Then
                                                   S_ErroBox "O Patrimonio não pode ser  alterado. Se deseja alterar o patrimonio " & vbCrLf & _
                                                             "Exclua do pedido e lance o patrimonio que deseja.", _
                                                             "Excluir a linha com o Patrimonio.", _
                                                             "Validação de Campo..."
                                                  .Col = 3: .SetFocus
                                                  Exit Sub
                                   End If
                                   
                                   If Trim(.Text) <> vbNullString Then
                                      S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                      .Text = Left(.Text, Len(.Text) - 1)
                                   End If
                                End If
                                If .Col = 5 Or .Col = 6 Or .Col = 7 Or .Col = 8 Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                   .Text = vbNullString
                                End If
                           Case 44
                                If EmpresaCNPJ <> "35.343.585/0001-27" Then
                                   If .Col = 1 Or .Col = 3 Or .Col = 7 Or .Col = 8 Then .Text = .Text + Chr(KeyAscii)
                                Else
                                   If .Col = 1 Or .Col = 2 Or .Col = 3 Or .Col = 7 Or .Col = 8 Then .Text = .Text + Chr(KeyAscii)
                                End If
                           Case Else
                                If .Col = 1 Or .Col = 2 Or .Col = 3 Then
                                   .Text = .Text + Chr(KeyAscii)
                                Else
                                   If EmpresaCNPJ <> "35.343.585/0001-27" Then
                                        If .Col = 3 Or .Col = 5 Or .Col = 6 Or .Col = 7 Or .Col = 8 Then
                                           If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                                        End If
                                   Else
                                        If .Col = 2 Or .Col = 3 Or .Col = 5 Or .Col = 6 Or .Col = 7 Or .Col = 8 Then
                                           If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                                        Else
                                           If EmpresaCNPJ <> "35.343.585/0001-27" And .Col = 2 Then .Text = .Text + Chr(KeyAscii)
                                        End If
                                   
                                   End If
                                End If
                 End Select
            End With
            Exit Sub

errMshfDetalhesKeyPress:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro na celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub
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
                                            Case 0 'Valor
                                                 If Trim(.Text) = "" Then
                                                    S_ErroBox "Não foi informado o valor da Parcela.", _
                                                              "Informe o valor para esta Parcela da Fatura.", _
                                                              "Validação de Campos"
                                                    
                                                    .Col = 0:  .SetFocus
                                                 Else
                                                    .Text = Format(.Text, cMaskCurrency)
                                                    .Col = 1:  .SetFocus
                                                 End If
                                                 S_ToMarkActiveCell .Col, .Row, MSHFlexGridPagamento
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
                                          If .Col = 0 Then .Text = vbNullString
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
                                            If .Col = 0 Then
                                              If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                                            End If
                                            If .Col = 1 Then
                                              .Text = .Text + Chr(KeyAscii)
                                               If Val(.TextMatrix(.Row, 1)) > 31 Then .Text = vbNullString
                                            
                                               If Len(.Text) = 2 Then .TextMatrix(.Row, 1) = .TextMatrix(.Row, 1) & "/"
                                               If Len(.Text) = 5 Then .TextMatrix(.Row, 1) = .TextMatrix(.Row, 1) & "/"
                                            End If
                                      Case Else
                                           'If .Col = 1 Then .Text = .Text + Chr(KeyAscii)
                                           If .Col = 0 Then
                                              If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                                           End If
                                      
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


Private Sub MSHFlexGridUltimosOrcamentos_DblClick()
        vrtIDOrcamento.Text = MSHFlexGridUltimosOrcamentos.TextMatrix(MSHFlexGridUltimosOrcamentos.Row, 1)
        If Trim(vrtIDOrcamento.Text) <> vbNullString Then
           With rstOrcamento
                If .RecordCount > 0 Then .MoveFirst
                .Find "ID_Orcamento=" & vrtIDOrcamento.Text
                If Not .EOF Then SToLoad
           End With
        End If
        S_EndOFMessage
End Sub



Private Sub txtAutomatico_Change()
       
        If Trim(txtAutomatico.Text) <> vbNullString Then
           With rstOrcamento
                If .RecordCount > 0 Then .MoveFirst
                   .Find "ID_Orcamento=" & txtAutomatico.Text
                   If Not .EOF Then SToLoad
           End With
         End If

        S_EndOFMessage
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

Private Sub txtBairroObra_GotFocus()
         With txtBairroObra
              .SelLength = .MaxLength
              .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtBairroObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCidadeObra.SetFocus
End Sub

Private Sub txtBairroObra_LostFocus()
        txtBairroObra.BackColor = IniColorLostFocus
End Sub

Private Sub SCarregarOrcamento()
         Dim rstGerarContrato As ADODB.Recordset
         Let SqlView = " Select * From Eventos_OrcamentosEquipamentos " & _
                       " Where ID_OrcamentoEquipamentos = " & txtOrcamento.Text
         Set rstGerarContrato = CreateObject("ADODB.RecordSet")
         Set rstGerarContrato.ActiveConnection = CnnConexao
             rstGerarContrato.Open SqlView, , adOpenKeyset, adCmdTable
         With rstGerarContrato
             If Not .EOF Then
                 ComboCliente.id = !ID_Cliente
                 IDObra = !ID_Obra
                 ComboVendedor.id = !ID_Vendedor
                 actDataInicioContrato.Text = IIf(IsNull(!DataInicioContrato), vbNullString, !DataInicioContrato)
                 txtDiasContrato.Text = IIf(IsNull(!DiasContrato), vbNullString, !DiasContrato)
                 txtVencimentoLocacao.Text = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
                 txtVencimentoLocacao.Text = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
                 txtObservação.Text = IIf(IsNull(!Observacao), vbNullString, !Observacao)
                 txtValorDesconto.Text = IIf(IsNull(!ValorDesconto), 0, Format(!ValorDesconto, cMaskCurrency))
                 txtValorFrete.Text = IIf(IsNull(!ValorFrete), 0, Format(!ValorFrete, cMaskCurrency))
             End If
         End With
         DadosDoCliente
         ScomboObra
         comboObra.id = rstGerarContrato!ID_Obra
         rstGerarContrato.Close
         Set rstGerarContrato = Nothing
      
         Rem *** CARREGANDO DADOS DO ORÇAMENTO ***
         Dim rstEquipamentos As New ADODB.Recordset
'         SqlView = ""
'         SqlView = "SELECT * From Eventos_OrcamentosEquipamentosItens "
'         SqlView = SqlView & " WHERE Eventos_OrcamentosEquipamentosItens.FlagExclusao=False "
'         SqlView = SqlView & " AND Eventos_OrcamentosEquipamentosItens.ID_OrcamentoEquipamento = " & txtOrcamento.Text
         
         'SqlView = "SELECT Eventos_OrcamentosEquipamentosItens.ID_Equipamento, Eventos_OrcamentosEquipamentosItens.Codigo, Eventos_OrcamentosEquipamentosItens.Equipamento, "
         'SqlView = SqlView & " Vendas_CadastroProdutos.FlagControlarEstoque , Eventos_OrcamentosEquipamentosItens.Unidade, Eventos_OrcamentosEquipamentosItens.quantidade, Eventos_OrcamentosEquipamentosItens.ValorUnitario, Eventos_OrcamentosEquipamentosItens.ValorTotal, Vendas_CadastroProdutosPatrimonio.Patrimonio, Vendas_CadastroProdutosPatrimonio.ValorVenda "
         'SqlView = SqlView & " FROM (Eventos_OrcamentosEquipamentosItens LEFT JOIN Vendas_CadastroProdutos ON Eventos_OrcamentosEquipamentosItens.ID_Equipamento = Vendas_CadastroProdutos.ID_Produto) LEFT JOIN Vendas_CadastroProdutosPatrimonio ON Vendas_CadastroProdutos.ID_Produto = Vendas_CadastroProdutosPatrimonio.ID_Produto "
         'SqlView = SqlView & " WHERE (((Eventos_OrcamentosEquipamentosItens.FlagExclusao)=False) AND ((Eventos_OrcamentosEquipamentosItens.ID_OrcamentoEquipamento)= " & txtOrcamento.Text & "))"
         
         SqlView = "SELECT Eventos_OrcamentosEquipamentosItens.ID_Equipamento, Eventos_OrcamentosEquipamentosItens.Codigo, Eventos_OrcamentosEquipamentosItens.Equipamento, "
         SqlView = SqlView & " Vendas_CadastroProdutos.FlagControlarEstoque , Eventos_OrcamentosEquipamentosItens.Unidade, Eventos_OrcamentosEquipamentosItens.quantidade, Eventos_OrcamentosEquipamentosItens.ValorUnitario, Eventos_OrcamentosEquipamentosItens.ValorTotal "
         SqlView = SqlView & " FROM (Eventos_OrcamentosEquipamentosItens LEFT JOIN Vendas_CadastroProdutos ON Eventos_OrcamentosEquipamentosItens.ID_Equipamento = Vendas_CadastroProdutos.ID_Produto) "
         SqlView = SqlView & " WHERE (((Eventos_OrcamentosEquipamentosItens.FlagExclusao)=False) AND ((Eventos_OrcamentosEquipamentosItens.ID_OrcamentoEquipamento)= " & txtOrcamento.Text & "))"
         Set rstEquipamentos = CreateObject("ADODB.RecordSet")
         Set rstEquipamentos.ActiveConnection = CnnConexao
             rstEquipamentos.Open SqlView, , adOpenKeyset, adCmdTable
         With rstEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst

                   Do While Not .EOF
                       If !ID_Equipamento > 0 Then
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 0) = !ID_Equipamento
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 2) = IIf(IsNull(!Equipamento), vbNullString, !Equipamento)
                            If !FlagControlarEstoque Then
                                MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 3) = FReturnPatrimonioEquipamento(!ID_Equipamento)
                                MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 5) = Format(FReturnValorReposicaoEquipamentos(!ID_Equipamento, FReturnPatrimonioEquipamento(!ID_Equipamento)), cMaskCurrency)
                            End If
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 4) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 6) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 7) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 9) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                            S_FlexGridColor MSHFlexGridOrcamento
                            MSHFlexGridOrcamento.AddItem vbNullString
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
         End With

         SCalculoTotalNaGrade
         
         ComboCliente.SetFocus
         S_EndOFMessage
End Sub
Private Sub DadosDoCliente()
On Error GoTo ErroIDCliente
        If ComboCliente.id <> 0 Then
            Dim rstCliente As New ADODB.Recordset
            SqlView = "SELECT ID_Cliente, Cnpj, InscricaoEstadual, Nome, Endereco, Numero, Bairro, Cidade, Estado, Contato, Telefone"
            SqlView = SqlView & " From Cadastro_Clientes "
            SqlView = SqlView & " AND Cadastro_Clientes.ID_Cliente = " & ComboCliente.id
            Set rstCliente = CreateObject("ADODB.RecordSet")
            Set rstCliente.ActiveConnection = CnnConexao
               rstCliente.Open SqlView, , adOpenKeyset, adCmdTable
            With rstCliente
                   If .RecordCount > 0 Then
                       If Not IsNull(!Endereco) Then txtEndereço.Text = !Endereco
                       If Not IsNull(!numero) Then txtNumero.Text = !numero
                       If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                       If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                       If Not IsNull(!Estado) Then txtEstado.Text = !Estado
                   End If
            End With
            rstCliente.Close
            Set rstCliente = Nothing
            ScomboObra
        End If
        S_EndOFMessage
        
ErroIDCliente:

End Sub
Private Sub txtCelularCliente_GotFocus()
         With txtCelularCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCelularCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(25).SetFocus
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

Private Sub txtCidadeObra_GotFocus()
        With txtCidadeObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCidadeObra_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtEstadoObra.SetFocus
End Sub

Private Sub txtCidadeObra_LostFocus()
        txtEstadoObra.BackColor = IniColorLostFocus
End Sub
Private Sub txtCnpjCliente_GotFocus()
        With txtCnpjCliente
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCnpjCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FOrcamento("Cnpj") Then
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
                rstCadastroCliente.Close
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

Private Sub txtComplementoObra_GotFocus()
        With txtComplementoObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtComplementoObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBairroObra.SetFocus
End Sub

Private Sub txtComplementoObra_LostFocus()
        txtComplementoObra.BackColor = IniColorLostFocus
End Sub

Private Sub txtComprador_GotFocus()
         With txtComprador
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtComprador_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtLocalEntrega.SetFocus
End Sub

Private Sub txtComprador_LostFocus()
        txtComprador.BackColor = IniColorLostFocus
End Sub

Private Sub txtCondicoesPagamento_GotFocus()
        With txtCondicoesPagamento
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCondicoesPagamento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
           'SVerificaVencimentoFatura
            SCondicaoDePagamento
            ComboFormaPagamento.SetFocus
         End If
End Sub
Private Function SVerificaVencimentoFatura() As Boolean
                 Dim CountVezes As Integer
                 If Len(Trim(txtCondicoesPagamento.Text)) = 0 Then txtCondicoesPagamento.Text = 0
                 If Len(Trim(actDataInicioContrato.Text)) = 0 Then
                          S_ErroBox "Não foi informada a Data de Inicio do Contrato.", _
                                    "Informe a data de inicio do contrato.", _
                                    "Consistencia de Dados..."
                          Exit Function
                  End If
          
                    'Trazer os dias e quantidade
                  SDiasParaFaturar txtCondicoesPagamento.Text & "/"
                  For CountVezes = 1 To UBound(aDiaFatura)
                              
                      ' Validar a data pelo Fim de Semana
                      ADataE = (CDate(actDataInicioContrato.Text) + (aDiaFatura(CountVezes) - 1))
                      Do While True
                               If Is_EndOFWeek(ADataE) Then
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
                      If Format(ADataE, "yyyy/mm/dd") < Format(Date, "yyyy/mm/dd") Then
                           S_ErroBox "Vencimento da Fatura, menor que a data atual.", _
                                     "Verifique a data de Vencimento da Fatura a ser gerada.", _
                                     "Consistência de Dados..."
                           Exit Function
                       
                       End If
                  Next

End Function
Private Sub txtCondicoesPagamento_LostFocus()
         SCondicaoDePagamento
         txtCondicoesPagamento.BackColor = IniColorLostFocus
End Sub

Private Sub txtContrato_GotFocus()
        With txtContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtSubContrato.SetFocus
End Sub

Private Sub txtContrato_LostFocus()
         txtContrato.BackColor = IniColorLostFocus
End Sub

Private Sub txtOrcamento_Change()
        If txtOrcamento.Text <> "" Then SCarregarOrcamento
End Sub

Private Sub txtValorDesconto_GotFocus()
         With txtValorDesconto
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtValorDesconto_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
              With MSHFlexGridOrcamento
                   .Col = 1
                   .Row = 1
                   .SetFocus
              End With
          ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
          End If
End Sub

Private Sub txtValorDesconto_LostFocus()
         If txtValorDesconto.Text = vbNullString Then txtValorDesconto.Text = "0,00"
         txtValorDesconto.Text = Format(txtValorDesconto.Text, cMaskCurrency)
         LabelTotalDesconto.Caption = txtValorDesconto.Text
         SCalculoTotalNaGrade
         txtValorDesconto.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescricaoFatura_GotFocus()
          With txtDescricaoFatura
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtDescricaoFatura_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyTab Then
             With MSHFlexGridOrcamento
                    .Col = 1: .SetFocus
             End With
        End If
End Sub

Private Sub txtDescricaoFatura_LostFocus()
         txtDescricaoFatura.BackColor = IniColorLostFocus
End Sub
Private Sub txtDiasContrato_GotFocus()
          With txtDiasContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
          WhereIm = False
End Sub
Private Sub SCalculaVencimentoContrato()
        If txtDiasContrato.Text = "" Then txtDiasContrato.Text = "1"
        If FlagPrazoLocacaoInclusive Then
             If Len(Trim(txtDiasContrato.Text)) > 0 And Len(Trim(actDataInicioContrato.Text)) > 0 Then txtVencimentoLocacao.Text = DateAdd("d", Val(txtDiasContrato.Text) - 1, actDataInicioContrato.Text)
        Else
             If Len(Trim(txtDiasContrato.Text)) > 0 And Len(Trim(actDataInicioContrato.Text)) > 0 Then txtVencimentoLocacao.Text = DateAdd("d", Val(txtDiasContrato.Text), actDataInicioContrato.Text)
        End If
End Sub
Private Sub txtDiasContrato_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
            SCalculaVencimentoContrato
            txtObservação.SetFocus
         End If
End Sub

Private Sub txtDiasContrato_LostFocus()
          SCalculaVencimentoContrato
          txtDiasContrato.BackColor = IniColorLostFocus
          If Not IsNumeric(txtDiasContrato.Text) Then txtDiasContrato.SetFocus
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

Private Sub txtEnderecoObra_GotFocus()
        With txtEnderecoObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEnderecoObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNroObra.SetFocus
End Sub

Private Sub txtEnderecoObra_LostFocus()
         txtEnderecoObra.BackColor = IniColorLostFocus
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

Private Sub txtEstadoObra_GotFocus()
        With txtEstadoObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEstadoObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(23).SetFocus
End Sub

Private Sub txtEstadoObra_LostFocus()
        txtEstadoObra.BackColor = IniColorLostFocus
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

Private Sub txtLocalEntrega_GotFocus()
        With txtLocalEntrega
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtLocalEntrega_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObservacaoFatura.SetFocus
End Sub

Private Sub txtLocalEntrega_LostFocus()
        txtLocalEntrega.BackColor = IniColorLostFocus
End Sub

Private Sub txtMotivoEncerramento_GotFocus()
        With txtMotivoEncerramento
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtMotivoEncerramento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(19).SetFocus
End Sub

Private Sub txtMotivoEncerramento_LostFocus()
        txtMotivoEncerramento.BackColor = IniColorLostFocus
End Sub

Private Sub txtNomeCliente_GotFocus()
        With txtNomeCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtNomeCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then MaskCepCliente.SetFocus
End Sub

Private Sub txtNomeCliente_LostFocus()
          txtNomeCliente.BackColor = IniColorLostFocus
End Sub

Private Sub TxtNomeObra_GotFocus()
         With TxtNomeObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub TxtNomeObra_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then MasCepObra.SetFocus
End Sub

Private Sub TxtNomeObra_LostFocus()
         TxtNomeObra.BackColor = IniColorLostFocus
End Sub

Private Sub txtNroCliente_GotFocus()
        With txtNroCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtNroCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtComplementoCliente.SetFocus
End Sub

Private Sub txtNroCliente_LostFocus()
        txtNroCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtNroObra_GotFocus()
         With txtNroObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtNroObra_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtComplementoObra.SetFocus
End Sub

Private Sub txtNroObra_LostFocus()
        txtNroObra.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservação_GotFocus()
         With txtObservação
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         WhereIm = False
End Sub

Private Sub txtObservação_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtSubLocação.SetFocus
End Sub

Private Sub txtObservação_LostFocus()
         txtObservação.BackColor = IniColorLostFocus
End Sub


Private Sub txtObservacaoFatura_GotFocus()
          With txtObservacaoFatura
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtObservacaoFatura_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyTab Then SToSave False
End Sub

Private Sub txtObservacaoFatura_LostFocus()
        txtObservacaoFatura.BackColor = IniColorLostFocus
End Sub


Private Sub txtPedidoCliente_GotFocus()
         With txtPedidoCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtPedidoCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtComprador.SetFocus
End Sub

Private Sub txtPedidoCliente_LostFocus()
        txtPedidoCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtSubContrato_GotFocus()
         With txtSubContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtSubContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If txtSubContrato.Text = vbNullString Then txtSubContrato.Text = "01"
           txtSubContrato.Text = F_Zero(txtSubContrato.Text, 2)
           actDataInicioContrato.SetFocus
        End If
End Sub

Private Sub txtSubContrato_LostFocus()
         txtSubContrato.BackColor = IniColorLostFocus
End Sub

Private Sub txtSubLocação_GotFocus()
            With txtSubLocação
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
            End With
            WhereIm = False
End Sub

Private Sub txtSubLocação_KeyPress(KeyAscii As Integer)
            If KeyAscii = vbKeyReturn Then txtValorDesconto.SetFocus
End Sub

Private Sub txtSubLocação_LostFocus()
            txtSubLocação.BackColor = IniColorLostFocus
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

Private Sub txtValorFrete_GotFocus()
        With txtValorFrete
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorFrete_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
              If Len(Trim(txtValorFrete.Text)) > 0 Then txtValorFrete.Text = Format(txtValorFrete.Text, cMaskCurrency)
              txtValorSeguro.SetFocus
         End If
End Sub

Private Sub txtValorFrete_LostFocus()
        txtValorFrete.BackColor = IniColorLostFocus
        If Len(Trim(txtValorFrete.Text)) = 0 Then txtValorFrete.Text = 0
        SCalculoTotalNaGrade
End Sub

Private Sub ComboCliente_GotFocus()
        S_LockButton Me, True
        WhereIm = False
End Sub

Private Sub ComboCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FOrcamento("Cliente") Then comboObra.SetFocus
           txtEndereço.Text = IIf(IsNull(ComboCliente.Column(3)), vbNullString, ComboCliente.Column(3))
           txtNumero.Text = IIf(IsNull(ComboCliente.Column(10)), vbNullString, ComboCliente.Column(10))
           txtBairro.Text = IIf(IsNull(ComboCliente.Column(4)), vbNullString, ComboCliente.Column(4))
           txtCidade.Text = IIf(IsNull(ComboCliente.Column(5)), vbNullString, ComboCliente.Column(5))
           txtEstado.Text = IIf(IsNull(ComboCliente.Column(6)), vbNullString, ComboCliente.Column(6))
           If Not IsNull(ComboCliente.Column(7)) Then txtCondicoesPagamento.Text = IIf(IsNull(ComboCliente.Column(7)), vbNullString, ComboCliente.Column(7))
           If Not IsNull(ComboCliente.Column(11)) Then LlbDiaFaturamento.Caption = IIf(IsNull(ComboCliente.Column(11)), vbNullString, ComboCliente.Column(11))
           
           'Verifica se Cliente está bloqueado
           SVerificaClienteBloqueado
           
           ScomboObra
        End If
End Sub

Private Sub comboObra_GotFocus()
        S_LockButton Me, True
        WhereIm = False
        If comboObra.id > 0 Then
            'SendKeys "{ENTER}", True
        End If
End Sub

Private Sub comboObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FOrcamento("Obra") Then ComboVendedor.SetFocus
        End If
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
               Case vbKeyF6: FrameCancelamento.Visible = True: FrameCancelamento.Top = 0
               Case vbKeyF7: SToSave False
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
                  Let VersaoWin = "Pedidos de Locação / Vendas."
                  Me.Left = (HBSLoc.Width - Me.Width) / 2
                  Me.Top = 60
                  Me.Caption = VersaoWin
                  S_BackColor Me
                  Show
                  vrtSituacao.BackColor = RGB(192, 223, 239)
                  vrtElaborado.BackColor = RGB(192, 223, 239)
                  vrtSituacao.BackColor = vbYellow
                  
        
        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let sqlOrcamento = "Select * From Vendas_Orcamentos " & _
                                     "Where Vendas_Orcamentos.FlagExclusao=False " & _
                                     " order by ID_Orcamento"
        S_Message "Abrindo o arquivo de Pedidos..."
                  Set rstOrcamento = CreateObject("ADODB.RecordSet")
                  Set rstOrcamento.ActiveConnection = CnnConexao
                      rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
        
        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  S_ShotCutKeyBaseboard rstOrcamento.AbsolutePosition, rstOrcamento.RecordCount, Me
                  SGradeTitulo
                  
        S_Message "Carregar combos"
                  SSTab1.Tab = 0
                  SCombos
                  SToNew
                  
        S_Message "Posicionamento de registro..."
                  If Left(EmpresaNome, 5) = "CILAN" Or EmpresaNome = "ENERGHISAN LOCAÇÕES LTDA" Or EmpresaCNPJ = "34.333.132/0001-57" Then
                     txtContrato.Enabled = True
                     txtSubContrato.Enabled = True
                  End If
                  ComboCliente.SetFocus
                  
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
        rstOrcamentoEquipamento.Close
        Set rstOrcamentoEquipamento = Nothing
        rstOrcamentoAcessorios.Close
        Set rstOrcamentoAcessorios = Nothing

End Sub
Private Sub SGerarContrato(FlagPatrimonio As Boolean)
        'FlagPatrimonio = True
        SToAtualizaValores
        SImprimirContrato vrtIDOrcamento.Text, FlagPatrimonio

End Sub
Private Sub STermoEntrega(TermoEntrega As Boolean)
On Error Resume Next

         If vrtIDOrcamento.Text = "" Then
            S_ErroBox "Para gerar o Termo de Entrega, o Pedido precisa ser gravado antes", _
                      "Pedido não gravado.", _
                      "Validação de Campo..."
            Exit Sub
         End If
         SImprimirTermoEntrega vrtIDOrcamento.Text, TermoEntrega
         S_EndOFMessage

End Sub

Private Sub GerarComprovante()

On Error Resume Next

        If Len(Trim(LblDataEncerrado.Caption)) = 0 Then
            S_ErroBox "Para gerar Comprovante de Encerramento encerrar primeiro o contrato", _
                      "Este Contrato não foi encerrado.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        
        SImprimirComprovante vrtIDOrcamento.Text
        S_EndOFMessage

End Sub

Private Sub SConsultarFatura()

        On Error GoTo ErrorConsultaFatura

        If Len(Trim(txtFatura.Text)) = 0 Then
            S_ErroBox "Não foi gerado fatura para este contrato. Gere a Fatura para depois consulta-la.", _
                      "Fatura Não Gerada.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        
        If rstOrcamento!FlagFaturaUnificada Then
                    Dim rstFaturasUnificadas As New ADODB.Recordset
                    Let SqlView = "Select * From Vendas_OrcamentosFaturasUnificadas " & _
                                      "Where (((Vendas_OrcamentosFaturasUnificadas.FlagExclusao)=False) and ((Vendas_OrcamentosFaturasUnificadas.ID_Empresa)=" & EmpresaID & ")) " & _
                                      "order by ID_OrcamentoFaturaUnificada"


                    Set rstFaturasUnificadas = CreateObject("ADODB.RecordSet")
                    Set rstFaturasUnificadas.ActiveConnection = CnnConexao
                        rstFaturasUnificadas.Open SqlView, , adOpenKeyset, adCmdTable
                   
                     rstFaturasUnificadas.Find "ID_OrcamentoFaturaUnificada = " & rstOrcamento!ID_FaturaUnificada
                     If Not rstOrcamento.EOF Then
            
                                    S_Message "Carregando View do Relatório..."
                                    'Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificada.rpt")
                                     If FlagDescricaoUnicaFatura Then
                                          Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificadaDescricaoUnica.rpt")
                                     Else
                                         Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(rstOrcamento!Situacao = "CANCELADO", "rptFaturaUnificadaCancelada.rpt", "rptFaturaUnificada.rpt"))
                                     End If
                                    Set pCrystalDatabase = pCrystalReport.Database
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview
            
                                    S_Message "Verificando localização da base de dados..."
                                    
                                    If Left(EmpresaNome, 7) <> "CASSIUS" Then
                                        Set pCrystalSubReport = pCrystalReport.OpenSubreport("Contratos")
                                        For Each pCrystalDatabaseTable In pCrystalSubReport.Database.Tables
                                            pCrystalDatabaseTable.Location = IniPathDataBase
                                        Next
                                    End If
                                    For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next
            
                                    If FlagDescricaoUnicaFatura Then
                                            pCrystalReport.RecordSelectionFormula = "{Vendas_OrcamentosFaturasUnificadas.FlagExclusao}=False " & _
                                                                                    " and {Vendas_OrcamentosFaturasUnificadas.ID_OrcamentoFaturaUnificada} = " & rstOrcamento!ID_FaturaUnificada
                                                                                    
                                    Else
                                            pCrystalReport.RecordSelectionFormula = "{Vendas_OrcamentosFaturasUnificadas.FlagExclusao}=False " & _
                                                                        " and {Vendas_OrcamentosFaturasUnificadas.ID_OrcamentoFaturaUnificada} = " & rstOrcamento!ID_FaturaUnificada & _
                                                                        " and {Vendas_OrcamentosFaturasUnificadasEquipamentos.ID_OrcamentoFaturaUnificada} = " & rstOrcamento!ID_FaturaUnificada
                                    End If
                                                                                                                                                                                              ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                                    ToolsIimpression.CRViewerRelatorios.ViewReport
                                    
                                    Set pCrystalReport = Nothing
                                    Set pCrystalDatabase = Nothing
                                    Set pCrystalDatabaseTables = Nothing
                                    Set pCrystalSubReport = Nothing
                                    
                     Else
                          S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
                     End If
                     rstFaturasUnificadas.Close
                     Set rstFaturasUnificadas = Nothing
        
        
        Else
        
                    'carregar os equipamentos e acessorios num só arquivo
                    
                     CnnConexao.Execute "Delete * from Temp_Relatorio"
                    
                     Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
                     StoCarregaEquipamentos vrtIDOrcamento.Text
            
                     Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
                     StoCarregaAcessorios vrtIDOrcamento.Text
                  
                     S_Message "Ativando Impressão de Fatura..."
                   
                     If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
                     rstOrcamento.Find "ID_Orcamento = " & vrtIDOrcamento.Text
                     If Not rstOrcamento.EOF Then
                                     If FlagDescricaoUnicaFatura Then
                                        If rstOrcamento!FlagTipoFatura = "1" Then
                                           Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaDescricaoUnica.rpt")
                                        Else
                                           Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptReciboFatura.rpt")
                                        End If
                                    Else
                                       If rstOrcamento!FlagTipoFatura = "1" Then
                                             Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(rstOrcamento!Situacao = "CANCELADO", "rptFaturaCancelada.rpt", "rptFatura.rpt"))
                                       Else
                                           Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptReciboFatura.rpt")
                                       End If
                                    End If
                                    Set pCrystalDatabase = pCrystalReport.Database
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_ImpPreview
            
                                    For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next
            
                                    pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                                            " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text
                                                                           
                                    ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                                    ToolsIimpression.CRViewerRelatorios.ViewReport
                                    Set pCrystalReport = Nothing
                                    Set pCrystalDatabase = Nothing
                                    Set pCrystalDatabaseTables = Nothing
                                    Set pCrystalSubReport = Nothing

                     Else
                          S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
                     End If
        
        End If
ErrorConsultaFatura:
        S_EndOFMessage

End Sub

Private Sub SImprimirFaturaCancelada()

        On Error Resume Next
        
        Set pCrystalReport = Nothing
        Set pCrystalDatabase = Nothing
        Set pCrystalDatabaseTables = Nothing
        Set pCrystalSubReport = Nothing
       
        If FaturaUnificada Then
                    Dim rstFaturasUnificadas As New ADODB.Recordset

                    Let SqlView = "Select * From Vendas_OrcamentosFaturasUnificadas " & _
                                      "Where (((Vendas_OrcamentosFaturasUnificadas.FlagExclusao)=False) and ((Vendas_OrcamentosFaturasUnificadas.ID_Empresa)=" & EmpresaID & ")) " & _
                                      "order by ID_OrcamentoFaturaUnificada"


                    Set rstFaturasUnificadas = CreateObject("ADODB.RecordSet")
                    Set rstFaturasUnificadas.ActiveConnection = CnnConexao
                        rstFaturasUnificadas.Open SqlView, , adOpenKeyset, adCmdTable
                   
                     rstFaturasUnificadas.Find "ID_OrcamentoFaturaUnificada = " & IDFaturaUnificadaCancelada
                     If Not rstFaturasUnificadas.EOF Then
            
                                    S_Message "Carregando View do Relatório..."
                                    Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificadaCancelada.rpt")
            
                                    Set pCrystalDatabase = pCrystalReport.Database
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview
            
                                    S_Message "Verificando localização da base de dados..."
                                    For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next
            
                                    pCrystalReport.RecordSelectionFormula = "{Vendas_OrcamentosFaturasUnificadas.FlagExclusao}=False " & _
                                                                " and {Vendas_OrcamentosFaturasUnificadas.ID_OrcamentoFaturaUnificada} = " & IDFaturaUnificadaCancelada & _
                                                                " and {Vendas_OrcamentosFaturasUnificadasEquipamentos.ID_OrcamentoFaturaUnificada} = " & IDFaturaUnificadaCancelada
                                    
                                    ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                                    ToolsIimpression.CRViewerRelatorios.ViewReport
                     Else
                          S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
                     End If
                     rstFaturasUnificadas.Close
                     Set rstFaturasUnificadas = Nothing
        
        Else
        
                    'carregar os equipamentos e acessorios num só arquivo
                     CnnConexao.Execute "Delete * from Temp_Relatorio"
                     Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
                     StoCarregaEquipamentos vrtIDOrcamento.Text
            
                     Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
                     StoCarregaAcessorios vrtIDOrcamento.Text
                  
                     Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaCancelada.rpt")
                     Set pCrystalDatabase = pCrystalReport.Database
                     Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                     S_Message "Parametros redefinidos pelo sistema..."
                     S_ImpPreview

                     S_Message "Verificando localização da base de dados..."
                     For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                         pCrystalDatabaseTable.Location = IniPathDataBase
                     Next

                     pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                             " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text

                     pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & FaturaCancelada & "'"
                     pCrystalReport.FormulaFields.GetItemByName("DataFatura").Text = "'" & DataFaturaCancelada & "'"
                     ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                     ToolsIimpression.CRViewerRelatorios.ViewReport

        End If
        Set pCrystalReport = Nothing
        Set pCrystalDatabase = Nothing
        Set pCrystalDatabaseTables = Nothing
        Set pCrystalSubReport = Nothing

        S_EndOFMessage
End Sub

Private Sub SGerarFatura(TipoFatura As Integer)
         
        On Error GoTo SErrorGerarFatura
        
        TipoGerarFatura = Str(TipoFatura)
        TipoFaturaFinanceiro = Str(TipoFatura)
        
        If MSHFlexGridPagamento.TextMatrix(1, 1) = "" Then
              S_ErroBox "Não foram geradas as parcelas da Fatura. Informe as condições de pagamento", _
                        "Gerar as parcelas", _
                        "Validação de Campo..."
              txtCondicoesPagamento.SetFocus
              Exit Sub
        End If
        If vrtIDOrcamento.Text = "" Then
            S_ErroBox "Para gerar Fatura, o Pedido precisa ser gravado antes", _
                      "Pedido não gravado.", _
                      "Validação de Campo..."
           Exit Sub
        End If
     
        If Len(Trim(txtFatura.Text)) > 0 Then
            S_ErroBox "Este contrato já gerou fatura. Não pode gerar mais de uma fatura.", _
                     "Fatura Gerada.", _
                     "Validação de Campo..."
            Exit Sub
        End If
        If vrtSituacao.Text = "CANCELADO" Then
                MsgBox "Este Pedido teve o contrato Cancelado." & vbCrLf & vbCrLf & "Não pode ser mais alterado.", vbCritical, "Verificação de Dados"
                Exit Sub
        End If
        
        If ComboCliente.id = 0 Then
            S_ErroBox "Informe o cliente para poder gerar a Fatura.", _
                      "Cliente não informado.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        'MSGAlerta.titulo = "Gerar Fatura"
        'MSGAlerta.Mensagem = "Preparando Dados para Impressão. Aguarde!"
        'MSGAlerta.Show
        'DoEvents
        
        'salva as informações da fatura
        If LabelTotalOrcamento.Caption <> ValorAtual Then
           S_ErroBox "Houve uma atualização no Valor do Pedido.", _
                     "Salve antes de Gerar a Fatura.", _
                     "Validação de Campo..."
            Exit Sub
        End If
        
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
                      If TipoFatura = 1 Then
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
                     rstUltimaFatura.Close
                     Set rstUltimaFatura = Nothing
                     
                     For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
                                If MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) <> vbNullString Then
                                    Let SqlView = "Insert Into Vendas_OrcamentosFaturas (ID_Empresa, ID_Orcamento, DataVencimento, Valor, DataCadastro) " & _
                                                      "Values " & _
                                                      "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) & "', " & Replace(Replace(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0), ".", ""), ",", ".") & ",'" & Date & "')"
                                    CnnConexao.Execute (SqlView)
                                End If
                     Next
                     Dim axTipoFatura As String
                     axTipoFatura = IIf(Trim(TipoGerarFatura) = "1", 1, 0)
                     With rstOrcamento
'                         If Not .EOF Then
'                            !NumeroFatura = IIf(IsNull(axUltimaFatura), vbNullString, axUltimaFatura)
'                            !DataFatura = Date
'                            !VencimentoFatura = MSHFlexGridPagamento.TextMatrix(1, 1)
'                            !ID_FormaPagamento = ComboFormaPagamento.id
'                            !ID_Banco = ComboBanco.id
'                            !ID_NaturezaOperação = ComboNaturezaOperacao.id
'                            !ID_SubGrupo = ComboSubGrupo.id
'                            !CondicoesPagamento = IIf(IsNull(txtCondicoesPagamento.Text), vbNullString, txtCondicoesPagamento.Text)
'                            !FlagTipoFatura = axTipoFatura
'                            .Update
'                         End If
                         CnnConexao.Execute "Update Vendas_Orcamentos set " & _
                                            "  NumeroFatura = '" & IIf(IsNull(axUltimaFatura), vbNullString, axUltimaFatura) & "'" & _
                                            ", DataFatura = '" & Date & "'" & _
                                            ", VencimentoFatura = '" & MSHFlexGridPagamento.TextMatrix(1, 1) & "'" & _
                                            ", ID_FormaPagamento = " & ComboFormaPagamento.id & _
                                            ", ID_Banco = " & ComboBanco.id & _
                                            ", ID_NaturezaOperação = " & ComboNaturezaOperacao.id & _
                                            ", ID_SubGrupo = " & ComboSubGrupo.id & _
                                            ", CondicoesPagamento = '" & IIf(IsNull(txtCondicoesPagamento.Text), vbNullString, txtCondicoesPagamento.Text) & "'" & _
                                            ", FlagTipoFatura = " & axTipoFatura & _
                                            "  Where ID_Orcamento = " & vrtIDOrcamento.Text
                         
                   
                     End With
                             
                 End If
             End With
             txtFatura.Text = axUltimaFatura
             txtDataFatura.Text = Date
        End If
        
        GerouFatura = True
        
        'carregar os equipamentos e acessorios num só arquivo
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         StoCarregaEquipamentos vrtIDOrcamento.Text
         
         Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
         StoCarregaAcessorios vrtIDOrcamento.Text
      
        'Insere no Financeiro
        SIntegrandoAoFinanceiro
        
        Sleep (1500)
        
        CnnConexao.CommitTrans
        
        S_Message "Ativando Impressão de Fatura..."
        On Error GoTo ErrorReport
       
                        
            Set pCrystalReport = Nothing
            Set pCrystalDatabase = Nothing
            Set pCrystalDatabaseTables = Nothing
            Set pCrystalSubReport = Nothing
            
            If FlagDescricaoUnicaFatura Then
                 If Trim(TipoGerarFatura) = "1" Then
                     Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaDescricaoUnica.rpt")
                 Else
                     Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptReciboFatura.rpt")
                 End If
            Else
                 If Trim(TipoGerarFatura) = "1" Then
                     Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFatura.rpt")
                 Else
                     Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptReciboFatura.rpt")
                 End If
            End If

            Set pCrystalDatabase = pCrystalReport.Database
            Set pCrystalDatabaseTables = pCrystalDatabase.Tables

            S_Message "Parametros redefinidos pelo sistema..."
            S_ImpPreview

            S_Message "Verificando localização da base de dados..."
            For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                pCrystalDatabaseTable.Location = IniPathDataBase
            Next

            pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                    " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text
                                                   
            ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
            ToolsIimpression.CRViewerRelatorios.ViewReport
            Set pCrystalReport = Nothing
            Set pCrystalDatabase = Nothing
            Set pCrystalDatabaseTables = Nothing
            Set pCrystalSubReport = Nothing

      rstOrcamento.Close
      Set rstOrcamento = Nothing
      Set rstOrcamento = CreateObject("ADODB.RecordSet")
      Set rstOrcamento.ActiveConnection = CnnConexao
          rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
               
      mcroundbuttonMenu(26).Visible = True
      mcroundbuttonMenu(13).Enabled = False
      FrameGerarDuplicata.Visible = False
      S_EndOFMessage
      Exit Sub
      
SErrorGerarFatura:
         'Unload MSGAlerta
         CnnConexao.RollbackTrans
         S_ErroBox "Erro ao gerar a fatura!!!", "Entre em contato com o suporte.", "Gerar Fatura..."
         FrameGerarDuplicata.Visible = False
         
ErrorReport:
      S_EndOFMessage
End Sub
Private Sub SEncerrarContrato()
         Dim sqlContratoEncerrado As String
        
        If MsgBox("Deseja Realmente Encerrar este Contrato?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Nota de Retorno...") = vbNo Then GoTo GoSToNotaRetorno
        
        S_Message "Encerrando Contrato " & TxtContratoEncerrado.Text
        
        If Len(Trim(TxtContratoEncerrado.Text)) = 0 Then
            S_ErroBox "Não foi informado o Contrato a ser Encerrado. Pesquise o contrato a ser Encerrado", _
                      "Contrato Não Informado.", _
                      "Validação de Campo..."
               Exit Sub
        End If
        
        If Len(Trim(ActDataEncerramentoContrato.Text)) = 0 Then
            S_ErroBox "Não foi informado a data que o contrato foi Encerrado.", _
                      "Informe a Data de Encerramento.", _
                      "Validação de Campo..."
               Exit Sub
        End If
        If Len(Trim(txtMotivoEncerramento.Text)) = 0 Then
            S_ErroBox "Não foi informado a motivo de encerramento do contrato.", _
                      "Informe a motivo de Encerramento.", _
                      "Validação de Campo..."
               Exit Sub
        End If
        
        With MSHFlexGridEncerramento
           For CountDetalhes = 1 To .Rows - 1
                If Trim(.TextMatrix(CountDetalhes, 0)) <> vbNullString And Trim(.TextMatrix(CountDetalhes, 7)) <> vbNullString Then
                     CnnConexao.Execute "Update Vendas_OrcamentosEquipamento set " & _
                                         " Observacao = '" & .TextMatrix(CountDetalhes, 7) & "'" & _
                                         " Where ID_Orcamento = " & IDOrcamento & " and  Patrimonio = '" & .TextMatrix(CountDetalhes, 3) & "'"
                   
                End If
          Next
        End With
        
        SqlView = "Update Vendas_Orcamentos " & _
                    "Set Situacao = 'ENCERRADO', " & _
                    "DataEncerramento = '" & ActDataEncerramentoContrato.Text & "', " & _
                    "EncerradoPor = '" & NomeUsuario & "', " & _
                    "MotivoEncerramento = '" & txtMotivoEncerramento.Text & "' " & _
                    "Where Contrato = '" & txtContrato.Text & "'"
        
        CnnConexao.Execute SqlView
         
       'Libera o Patrimonio
       'Dim CountDetalhes As Integer
       With MSHFlexGridOrcamento
           For CountDetalhes = 1 To .Rows - 1
                If Trim(.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
                     CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set " & _
                                         " ID_Cliente = 0 , " & _
                                         " ID_Pedido = 0 , " & _
                                         " ID_Obra = 0 , " & _
                                         " Contrato = Null " & _
                                         " Where Patrimonio = '" & .TextMatrix(CountDetalhes, 3) & "'"
                   
                End If
          Next
      End With

      Let sqlContratoEncerrado = "SELECT Vendas_CadastroProdutosPatrimonio.ID_Patrimonio, Vendas_CadastroProdutosPatrimonio.Patrimonio, Vendas_CadastroProdutosPatrimonio.ID_Pedido, Vendas_Orcamentos.Situacao" & _
                                 " FROM Vendas_CadastroProdutosPatrimonio LEFT JOIN Vendas_Orcamentos ON Vendas_CadastroProdutosPatrimonio.ID_Pedido = Vendas_Orcamentos.ID_Orcamento " & _
                                 " WHERE Vendas_Orcamentos.Situacao = 'ENCERRADO' AND Vendas_CadastroProdutosPatrimonio.FlagExclusao=False"
                                 
      Set rstContratoEncerrado = CreateObject("ADODB.RecordSet")
      Set rstContratoEncerrado.ActiveConnection = CnnConexao
          rstContratoEncerrado.Open sqlContratoEncerrado, , adOpenKeyset, adCmdTable
      With rstContratoEncerrado
          If .RecordCount > 0 Then .MoveFirst
          Do While Not .EOF
                 CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set " & _
                                    " ID_Cliente = 0 " & _
                                    ",ID_Pedido = 0  " & _
                                    ",ID_Obra = 0  " & _
                                    ",Contrato = Null  " & _
                                    " Where Vendas_CadastroProdutosPatrimonio.ID_Patrimonio = " & !ID_Patrimonio
                 .MoveNext
           Loop
           rstContratoEncerrado.Close
           Set rstContratoEncerrado = Nothing
      End With
      
      Let sqlOrcamento = "Select * From Vendas_Orcamentos " & _
                         "Where (((Vendas_Orcamentos.FlagExclusao)=False) and ((Vendas_Orcamentos.ID_Empresa)=" & EmpresaID & ")) " & _
                         "order by ID_Orcamento"

     S_Message "Abrindo o arquivo de Pedidos..."
     Set rstOrcamento = CreateObject("ADODB.RecordSet")
     Set rstOrcamento.ActiveConnection = CnnConexao
         rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
    
     txtAutomatico.Text = LabelCodigo.Caption
 
     MsgBox "Contrato Encerrado com sucesso.", vbExclamation, "Contrato Encerrado"
     
     FrameEncerrarContrato.Visible = False
     If FlagEmitirNFe Then
            If MsgBox("Deseja Gerar a Nota de Retorno de Remessa?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Nota de Retorno...") = vbNo Then GoTo GoSToNotaRetorno
            
            FaturamentoNfe.Show
            FaturamentoNfe.txtContrato.Text = F_Zero(txtContrato.Text, 5)
            FaturamentoNfe.CboNaturezaOperacao.id = 69
            FaturamentoNfe.CboTipoOperacao.id = 2
            FaturamentoNfe.cboTipoOperacaoDestino.id = 1
            FaturamentoNfe.txtInformacoesComplementaresContribuinte.Text = "Obra " & comboObra.Text & vbCrLf & "Contrato: " & F_Zero(txtContrato.Text, 5) & vbCrLf & "Periodo Locação: " & actDataInicioContrato.Text & " a " & txtVencimentoLocacao.Text & vbCrLf & "Devolução referente a nota fiscal de Remessa: " & TxtNotaFiscal.Text
            SToExit
    Else
        GerarComprovante
    End If

GoSToNotaRetorno:
      S_EndOFMessage
End Sub
Private Sub SAcessorios(argID As Integer)
On Error Resume Next
        Dim rstAcessorios As New ADODB.Recordset
        Dim CmdAcessorios As New ADODB.Command
        
        Set CmdAcessorios.ActiveConnection = CnnConexao
            CmdAcessorios.CommandText = "SPReturn_ProdutosAcessorios"
        Set rstAcessorios = CmdAcessorios.Execute(, argID, adCmdStoredProc)
        With rstAcessorios
              Do While Not .EOF
                        
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 0) = !ID_Componente
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 4) = IIf(IsNull(!quantidade), vbNullString, !quantidade * QtdeEquipamento)
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 5) = Format(FReturnValorFaixaAcessorio(!ID_Componente, txtDiasContrato.Text), cMaskCurrency)
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 6) = 0
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 7) = IIf(IsNull(MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 4)), 0, Format(MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 4) * MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 5), cMaskCurrency))
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 9) = IIf(IsNull(!ValorVenda), 0, !ValorVenda)
                       MSHFlexGridAcessorios.AddItem vbNullString
                       .MoveNext
               Loop
               .Close
               Set rstAcessorios = Nothing
               Set CmdAcessorios = Nothing
         End With

End Sub

Private Sub SIntegrandoAoFinanceiro()
        On Error GoTo ErroFinanceiro
            'se este pedido gerou uma receita, será excluida e lançada novamente
            'CnnConexao.Execute "Delete * from Financeiro_Financas Where ID_Pedido = " & vrtIDOrcamento.Text

            Dim rstFinanceiro As New ADODB.Recordset
            Dim CountDetalhes As Integer

            Let SqlView = "Select * From Financeiro_Financas " & _
                          "Where Financeiro_Financas.FlagOperacao= True " & _
                          "Order by Financeiro_Financas.ID_Financas"
            Set rstFinanceiro = CreateObject("ADODB.RecordSet")
            Set rstFinanceiro.ActiveConnection = CnnConexao
                rstFinanceiro.Open SqlView, , adOpenKeyset, adCmdTable
            With rstFinanceiro
                 For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
                     If Trim(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
                           .AddNew
                           !ID_Empresa = EmpresaID
                           !DataCadastro = Date
                           !ID_Estabelecimento = ComboCliente.id
                           !ID_TipoDocumento = 9
                           !Documento = txtContrato.Text   'IIf(axUltimaFatura = 0, Null, axUltimaFatura)
                           !NotaFiscal = IIf(axUltimaFatura = 0, Null, axUltimaFatura)
                           !Tipo = Trim(TipoFaturaFinanceiro)
                           !ID_SubGrupo = ComboSubGrupo.id
                           !ID_FormaPagamento = ComboFormaPagamento.id
                           !Valor = Replace(Replace(LabelTotalOrcamento.Caption, ".", ""), ",", ".")   'IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0) = vbNullString, 0, CDbl(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)))
                           !DataPrevisao = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
                           !DataVencimento = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
                           !ID_Banco = ComboBanco.id
                           If FlagBaixaReceita Then    'Or Left(txtCondicoesPagamento.Text, 1) = "0"
                               If DateDiff("d", actDataInicioContrato.Text, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1)) <= 0 Then
                                    !DataPagamento = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
                                    !ValorPago = Replace(Replace(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0), ".", ""), ",", ".")
                                    !FlagStatus = True
                               End If
                           Else
                              !DataPagamento = Null
                              !ValorPago = 0
                              !FlagStatus = False
                           End If
                           
                           !Objeto = actDataInicioContrato.Text & " A " & txtVencimentoLocacao.Text
                           !ID_Pedido = vrtIDOrcamento.Text
                           !FlagOperacao = True
                           'IIf(txtCondicoesPagamento.Text = "0", True, False)
                           .Update
                           .Requery
                     End If
                  Next
            End With
            rstFinanceiro.Close
            Set rstFinanceiro = Nothing
            Exit Sub
ErroFinanceiro:
            MsgBox "Ocorreu um erro ao gerar o lançamento no Financeiro. Financeiro não foi atualizado!", vbExclamation + vbOKOnly, "Consistência de Dados"
End Sub

Private Sub txtValorSeguro_GotFocus()
         With txtValorSeguro
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtValorSeguro_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
                If Len(Trim(txtValorSeguro.Text)) > 0 Then txtValorSeguro.Text = Format(txtValorSeguro.Text, cMaskCurrency)
                txtPedidoCliente.SetFocus
         End If
End Sub

Private Sub txtValorSeguro_LostFocus()
        txtValorSeguro.BackColor = IniColorLostFocus
        If Len(Trim(txtValorSeguro.Text)) = 0 Then txtValorSeguro.Text = 0
        SCalculoTotalNaGrade
End Sub


Private Sub SCadastroCliente()
        Dim rstCadastroCliente As New ADODB.Recordset
        Dim rstClienteExiste  As New ADODB.Recordset
        Dim IDAdicaoCliente As Integer
        txtCnpjCliente.Text = F_OnlyNumbers(txtCnpjCliente.Text)
        If Len(F_OnlyNumbers(txtCnpjCliente.Text)) = 11 Then txtCnpjCliente.Text = Left(txtCnpjCliente.Text, 3) + "." + Mid(txtCnpjCliente.Text, 4, 3) + "." + Mid(txtCnpjCliente.Text, 7, 3) + "-" + Right(txtCnpjCliente.Text, 2)
        If Len(F_OnlyNumbers(txtCnpjCliente.Text)) = 14 Then txtCnpjCliente.Text = Left(txtCnpjCliente.Text, 2) + "." + Mid(txtCnpjCliente.Text, 3, 3) + "." + Mid(txtCnpjCliente.Text, 6, 3) + "/" + Mid(txtCnpjCliente.Text, 9, 4) + "-" + Right(txtCnpjCliente.Text, 2)
        SqlView = "Select * from Cadastro_Clientes Where Cnpj = '" & txtCnpjCliente.Text & "'"
        rstClienteExiste.Open SqlView, CnnConexao, adOpenKeyset, adCmdTable
        With rstClienteExiste
             If Not .EOF Then
                 MsgBox "Esse cliente já consta no Banco de Dados!", vbExclamation + vbOKOnly, "Consiste Dados"
                 Exit Sub
             End If
        End With
        rstClienteExiste.Close
        Set rstClienteExiste = Nothing
        
        If Not FOrcamento("CepCadastroCliente") Then GoTo GoSToCadastroCliente
            
        If Trim(txtCnpjCliente.Text) <> vbNullString And Trim(txtNomeCliente.Text) <> vbNullString Then
               rstCadastroCliente.Open "Select * From Cadastro_Clientes Where ((Cadastro_Clientes.FlagExclusao)=False)", CnnConexao, adOpenKeyset, adCmdTable
               With rstCadastroCliente
                      .AddNew
                      !ID_Empresa = EmpresaID
                      !CNPJ = IIf(Trim(txtCnpjCliente.Text) = vbNullString, Null, txtCnpjCliente.Text)
                      !InscricaoEstadual = IIf(Trim(txtInscricaoEstadualCliente.Text) = vbNullString, Null, txtInscricaoEstadualCliente.Text)
                      !Nome = IIf(Trim(txtNomeCliente.Text) = vbNullString, Null, txtNomeCliente.Text)
                      !Fantasia = IIf(Trim(txtNomeCliente.Text) = vbNullString, Null, Left(txtNomeCliente.Text, 20))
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
               ScomboCliente
               ComboCliente.id = IDAdicaoCliente
        End If
        ComboCliente.SetFocus
        
GoSToCadastroCliente:
 
End Sub


Private Sub SCadastroObra()
        Dim CadastrarEstabelecimento As String
        Dim rstCadastroObra As New ADODB.Recordset
        Dim IDAdicao As Integer
        
        If Trim(TxtNomeObra.Text) <> vbNullString Then
               rstCadastroObra.Open "Select * From Vendas_CadastroObras Where ((Vendas_CadastroObras.FlagExclusao)=False)", CnnConexao, adOpenKeyset, adCmdTable
               With rstCadastroObra
                      .AddNew
                      !ID_Cliente = ComboCliente.id
                      !ID_Empresa = EmpresaID
                      !ID_Situacao = 1
                      !Nome = IIf(Trim(TxtNomeObra.Text) = vbNullString, Null, TxtNomeObra.Text)
                      !Fantasia = IIf(Trim(TxtNomeObra.Text) = vbNullString, Null, Left(TxtNomeObra.Text, 45))
                      !cep = IIf(Trim(MasCepObra.Text) = vbNullString, Null, MasCepObra.Text)
                      !Endereco = IIf(Trim(txtEnderecoObra.Text) = vbNullString, Null, txtEnderecoObra.Text)
                      !numero = IIf(Trim(txtNroObra.Text) = vbNullString, Null, txtNroObra.Text)
                      !Complemento = IIf(Trim(txtComplementoObra.Text) = vbNullString, Null, txtComplementoObra.Text)
                      !Bairro = IIf(txtBairroObra.Text = vbNullString, Null, txtBairroObra.Text)
                      !Cidade = IIf(txtCidadeObra.Text = vbNullString, Null, txtCidadeObra.Text)
                      !Estado = IIf(Trim(txtEstadoObra.Text) = vbNullString, Null, txtEstadoObra.Text)
                      .Update
                      .Requery
                      IDAdicao = CnnConexao.Execute("Select max(ID_Obras) From Vendas_CadastroObras")(0).Value
                      rstCadastroObra.Close
                      Set rstCadastroObra = Nothing
               End With
               ScomboObra
               comboObra.id = IDAdicao
        End If
        
        comboObra.SetFocus
End Sub

Private Sub vrtIDOrcamento_Change()
           On Error Resume Next

           S_Message "Busca pelo Pedido..."
                   If Trim(txtAutomatico.Text) <> vbNullString Then
                      If Len(Trim(vrtIDOrcamento.Text)) > 0 Then
                            With rstOrcamento
                                 If .RecordCount > 0 Then .MoveFirst
                                    .Find "ID_Orcamento=" & vrtIDOrcamento.Text
                                    If Not .EOF Then SToLoad
                            End With
                      End If
                    End If

        S_EndOFMessage
End Sub
Private Sub SCarregarEquipamentosEncerramento()

         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command
         Dim Forloop As Integer
         Dim CountForItens As Integer
         Set cmdEquipamentos.ActiveConnection = CnnConexao
             cmdEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstEquipamentos = cmdEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstEquipamentos
                SGradeEncerramento
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                       If !ID_Equipamento > 0 Then
                           If !QuantidadeDevolvida < !quantidade Then
                                    CountForItens = CountForItens + 1
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 0) = !ID_Equipamento
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 3) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 4) = IIf(IsNull(!UnidadeMedida), vbNullString, !UnidadeMedida)
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 5) = Format(IIf(IsNull(!Preco), 0, !Preco), cMaskCurrency)
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 6) = IIf(IsNull(!quantidade - !QuantidadeDevolvida), vbNullString, !quantidade - !QuantidadeDevolvida)
                                    If !FlagRetornarParaManutenção Then
                                        With MSHFlexGridEncerramento
                                            For Forloop = 0 To .Cols - 1
                                                 .Row = CountForItens
                                                 .Col = Forloop
                                                 .CellBackColor = vbGreen
                                                 .CellForeColor = vbBlack 'Muda a Cor da Letra
                                            Next
                                         End With
                                    End If
                                    MSHFlexGridEncerramento.AddItem vbNullString
                           End If
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
End Sub
Private Sub GerarOrdemServico()
On Error GoTo ErrorGerarOrdemServico

       If txtIDOrdemServico.Text = vbNullString Then SGravarOrdemServico
       SImprimirOrdemServico txtIDOrdemServico.Text
         
ErrorGerarOrdemServico:
      S_EndOFMessage
End Sub
Private Sub SGravarOrdemServico()

         Dim IdOS As Long
         Dim FlagEquipamentosParaManutencao As Boolean
         Dim CountFor As Integer
         FlagEquipamentosParaManutencao = False
         
         'verifica se há algum equipamento marcado para Manutenção
          With MSHFlexGridEncerramento
                  For CountFor = 1 To .Rows - 1
                      If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                             .Col = 1
                             .Row = CountFor
                             If .CellBackColor = vbGreen Then FlagEquipamentosParaManutencao = True
                       End If
                   Next
          End With
         
         
          If FlagEquipamentosParaManutencao Then
                      Let SqlView = "Select * From Eventos_OrdemServico " & _
                                            "Where FlagExclusao =False " & _
                                            "order by ID_OrdemServico"
                     Set rstOrdemServico = CreateObject("ADODB.RecordSet")
                     Set rstOrdemServico.ActiveConnection = CnnConexao
                         rstOrdemServico.Open SqlView, , adOpenKeyset, adCmdTable
                     With rstOrdemServico
                                   .AddNew
                                   !ID_Empresa = EmpresaID
                                   !ID_Orçamento = vrtIDOrcamento.Text
                                   !Contrato = TxtContratoEncerrado.Text
                                   !FlagLiberado = False
                                   !Elaborado = pUsuarioLogado
                                   !DataCadastro = Date
                                   .Update
                                   .Requery
                                   Let IdOS = CnnConexao.Execute("Select max(ID_OrdemServico) From Eventos_OrdemServico")(0).Value
                                   txtIDOrdemServico.Text = IdOS
                          End With
                          rstOrdemServico.Close
                          Set rstOrdemServico = Nothing
                        
                          With MSHFlexGridEncerramento
                              For CountFor = 1 To .Rows - 1
                                  If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                                         .Col = 1
                                         .Row = CountFor
                                         If .CellBackColor = vbGreen Then
                                                'CnnConexao.Execute "Insert into Eventos_OrdemServico (ID_Empresa, ID_OrdemServico, ID_Equipamento, Descricao, Patrimonio, Quantidade, Observacao, DataCadastro) " & _
                                                '                   "Values " & _
                                                '                   "(" & EmpresaID & ", " & IdOS & ", " & .TextMatrix(CountFor, 0) & ", '" & .TextMatrix(CountFor, 2) & "', '" & .TextMatrix(CountFor, 3) & "', " & .TextMatrix(CountFor, 6) & ", '" & .TextMatrix(CountFor, 7) & "', '" & Date & "')"
                                            
                                                CnnConexao.Execute "Insert into Eventos_OrdemServicoItens (ID_Empresa, ID_OrdemServico, ID_Equipamento, Descricao, Patrimonio, Quantidade, Observacao, DataCadastro) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", " & IdOS & ", " & .TextMatrix(CountFor, 0) & ", '" & .TextMatrix(CountFor, 2) & "', '" & .TextMatrix(CountFor, 3) & "', " & .TextMatrix(CountFor, 6) & ", '" & .TextMatrix(CountFor, 7) & "', '" & Date & "')"
                                                CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set FlagManutencao = True " & _
                                                                   " where Patrimonio = '" & .TextMatrix(CountFor, 3) & "'"
                                         End If
                                   End If
                               Next
                           End With
         End If
         S_EndOFMessage
End Sub

Private Sub SGerarNumeroContrato()
        If txtContrato.Text <> vbNullString Then Exit Sub
                  
                   Dim rstUltimoContrato As New ADODB.Recordset
                   Dim rstContratoExiste As New ADODB.Recordset
                   Dim ContratoExiste As Boolean
                   Dim Contador As Integer
                   
                   'Verifica se Proximo Numero de Contrato existe no banco de dados
                   Let SqlView = "Select * From Vendas_ConfiguracaoFaturamento "
                                 ' "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
                   Set rstUltimoContrato = CreateObject("ADODB.RecordSet")
                   Set rstUltimoContrato.ActiveConnection = CnnConexao
                       rstUltimoContrato.Open SqlView, , adOpenKeyset, adCmdTable
                   Contador = 1
                   Do While True
                        With rstUltimoContrato
                                If .RecordCount > 0 Then
                                   .MoveLast: .MoveFirst
                                   If Not !FlagExclusao Then
                                            CnnConexao.Execute "Update Vendas_ConfiguracaoFaturamento set FlagExclusao = 1"
                                            txtContrato.Text = Val(!UltimoContrato) + Contador
                                            txtContrato.Text = F_Zero(Str(txtContrato.Text), 5)
                                            
                                            Let SqlView = "Select Contrato From Vendas_Orcamentos " & _
                                                          "Where Contrato = '" & txtContrato.Text & "'"
                                                                    
                                            Set rstContratoExiste = CreateObject("ADODB.RecordSet")
                                            Set rstContratoExiste.ActiveConnection = CnnConexao
                                                rstContratoExiste.Open SqlView, , adOpenKeyset, adCmdTable
                                            If rstContratoExiste.RecordCount = 0 Then
                                               CnnConexao.Execute "Update Vendas_ConfiguracaoFaturamento set UltimoContrato = '" & txtContrato.Text & "'"
                                               txtSubContrato.Text = "01"
                                               CnnConexao.Execute "Update Vendas_ConfiguracaoFaturamento set FlagExclusao = 0"
                                               Exit Do
                                            Else
                                               Contador = Contador + 1
                                            End If
                                            
                                    Else
                                            MsgBox "Numeração de Contrato sendo atualizado. Tecle Enter ", vbExclamation + vbOKOnly, "Controle de Numeração"
                                            'Sleep 2000
                                            Let SqlView = "Select * From Vendas_ConfiguracaoFaturamento "
                               
                                            Set rstUltimoContrato = CreateObject("ADODB.RecordSet")
                                            Set rstUltimoContrato.ActiveConnection = CnnConexao
                                                rstUltimoContrato.Open SqlView, , adOpenKeyset, adCmdTable
                                            CnnConexao.Execute "Update Vendas_ConfiguracaoFaturamento set FlagExclusao = 0"
                                    End If
                                Else
                                   Exit Do
                                End If
                       End With
                   Loop
                   rstUltimoContrato.Close
                   
End Sub


Private Sub EquipamentosTempRelatorio()
         'carregar os equipamentos e acessorios num só arquivo
        
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         StoCarregaEquipamentos vrtIDOrcamento.Text
         
         Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
         StoCarregaAcessorios vrtIDOrcamento.Text
        
End Sub
Private Function FReturnPatrimonioEquipamento(IDEquipamento As Integer)

            Set cmdCarregaPatrimonio.ActiveConnection = CnnConexao
                cmdCarregaPatrimonio.CommandText = "SPVendas_ReturnPatrimonioEquipamentoControlaEstoque"
            Set rstCarregaPatrimonio = cmdCarregaPatrimonio.Execute(, IDEquipamento, adCmdStoredProc)
            With rstCarregaPatrimonio
                If .RecordCount > 0 Then
                    If Not IsNull(!PATRIMONIO) Then FReturnPatrimonioEquipamento = !PATRIMONIO
                End If
                .Close
                Set cmdCarregaPatrimonio = Nothing
            End With
End Function
Private Function FReturnValorReposicaoEquipamentos(argEquipamento As Integer, argPatrimonio As String) As Currency
        Dim rstValorReposicaoEquipamento As New ADODB.Recordset
        Dim cmdValorReposicaoEquipamento As New ADODB.Command
        
        Set cmdValorReposicaoEquipamento.ActiveConnection = CnnConexao
            cmdValorReposicaoEquipamento.CommandText = "SPVendas_ReturnProdutosValorReposicao"
        Set rstValorReposicaoEquipamento = cmdValorReposicaoEquipamento.Execute(, Array(argEquipamento, argPatrimonio), adCmdStoredProc)
        With rstValorReposicaoEquipamento
             If .RecordCount > 0 Then
                 If Not IsNull(!ValorVenda) Then FReturnValorReposicaoEquipamentos = !ValorVenda
             Else
                 FReturnValorReposicaoEquipamentos = 0
             End If
        End With
        rstValorReposicaoEquipamento.Close
        Set cmdValorReposicaoEquipamento = Nothing
End Function

Private Function FReturnValorReposicaoAcessorios(argAcessorio As Integer) As Currency
        Dim rstValorReposicaoAcessorio As New ADODB.Recordset
        Dim cmdValorReposicaoAcessorio As New ADODB.Command
        
        Set cmdValorReposicaoAcessorio.ActiveConnection = CnnConexao
            cmdValorReposicaoAcessorio.CommandText = "SPVendas_ReturnAcessoriosValorReposicao"
        Set rstValorReposicaoAcessorio = cmdValorReposicaoAcessorio.Execute(, argAcessorio, adCmdStoredProc)
        With rstValorReposicaoAcessorio
             If .RecordCount > 0 Then
                 If Not IsNull(!ValorVenda) Then FReturnValorReposicaoAcessorios = !ValorVenda
                 Exit Function
             End If
        End With
        rstValorReposicaoAcessorio.Close
        Set cmdValorReposicaoAcessorio = Nothing
        FReturnValorReposicaoAcessorios = 0
        
End Function
Private Function FCalculaTotalReposicaoEquipamentos()
        TotalReposicao = 0
        With MSHFlexGridOrcamento
            For CountDetalhes = 1 To .Rows - 1
                If .TextMatrix(CountDetalhes, 0) <> "" And .TextMatrix(CountDetalhes, 6) <> "" Then
                   TotalReposicao = TotalReposicao + (.TextMatrix(CountDetalhes, 6) * FReturnValorReposicaoEquipamentos(.TextMatrix(CountDetalhes, 0), .TextMatrix(CountDetalhes, 3)))
                End If
            Next
        End With
        
        With MSHFlexGridAcessorios
            For CountDetalhes = 1 To .Rows - 1
                If .TextMatrix(CountDetalhes, 0) <> "" And .TextMatrix(CountDetalhes, 4) <> "" Then
                   TotalReposicao = TotalReposicao + (.TextMatrix(CountDetalhes, 4) * FReturnValorReposicaoAcessorios(.TextMatrix(CountDetalhes, 0)))
                End If
            Next
        End With

End Function


'****************************************************
'     BOLETOS
'****************************************************
Private Sub GerarBoletos()
  If txtFatura.Text = "" Then
            S_ErroBox "Contrato não foi faturado ainda. O Boleto só pode ser gerado após ser Faturado. ", _
                      "Gere a Fatura do Contrato primeiro.", _
                      "Validação de Campo..."
            Exit Sub
  End If
  If txtNossoNumero.Text <> "" Then
            S_ErroBox "Ja foi gerado boleto para esse contrato. ", _
                      "Boleto Gerado.", _
                      "Validação de Campo..."
            Exit Sub
  End If
  CarregaConfiguracao
  DadosBoleto
  If FlagFaltamDadosBoleto Then Exit Sub
  
  Dim Retorno As BoletoX.spdRetIncluirLista
  Set Retorno = FBoletoX.Incluir(EventosBoletos.txtTx2.Text)
  Dim listaIdsIntegracao As String
  Dim strRetorno As String
  Dim Situacao As String
  Dim i As Integer

  EventosBoletos.txtRetorno.Text = ".:: INCLUIR BOLETO ::."
  EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine & "Mensagem : " & Retorno.Mensagem
  EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine & "Status : " & Retorno.status
  EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine

  For i = 0 To Retorno.Count - 1
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Item : " & CStr(i + 1) & vbNewLine
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Número Documento : " & Retorno.Item(i).NumeroDocumento & vbNewLine
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Id Integração : " & Retorno.Item(i).IDIntegracao & vbNewLine
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Situação : " & Retorno.Item(i).Situacao & vbNewLine
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Nosso Número : " & Retorno.Item(i).NossoNumero & vbNewLine
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Banco : " & Retorno.Item(i).Banco & vbNewLine
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Conta : " & Retorno.Item(i).conta & vbNewLine
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Convênio : " & Retorno.Item(i).Convenio & vbNewLine
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Erro : " & Retorno.Item(i).Erro & vbNewLine
    ErroBoleto = Retorno.Item(i).Erro
    Situacao = Retorno.Item(i).Situacao
    If i = 0 Then
       listaIdsIntegracao = Retorno.Item(i).IDIntegracao
    Else
       listaIdsIntegracao = listaIdsIntegracao & "," & Retorno.Item(i).IDIntegracao
    End If

    IDIntegracao = listaIdsIntegracao

  Next i
  'Sleep 3000
  If Situacao = "FALHA" Or Situacao = "" Or IDIntegracao = "" Then
        S_ErroBox "A Situação do boleto com Falha. ", _
                  "A operação não irá continuar. Motivo " & ErroBoleto, _
                  "Validação de Campos"
        Exit Sub
  Else
        FVerificaSitucaoBoleto (Situacao)
  End If
  
End Sub

Private Function FVerificaSitucaoBoleto(Situacao As String)

        Select Case Situacao
               Case "SALVO"
                    FSalvo (IDIntegracao)
               Case "REGISTRADO"
                    FRegistrado (IDIntegracao)
                    Exit Function
               Case "FALHA"
                    If Not FFalha(IDIntegracao) Then Exit Function
               Case "EMITIDO"
                    FEmitido (IDIntegracao)
                    Exit Function
               Case "REJEITADO"
                   If Not FFalha(IDIntegracao) Then Exit Function
               Case "LIQUIDADO"
                   If Not FLiquidado(IDIntegracao) Then Exit Function
               Case "BAIXADO"
                   If Not FBaixado(IDIntegracao) Then Exit Function
               Case "PENDENTE_RETENTATIVA"
                   If Not FRetentativa(IDIntegracao) Then Exit Function
         End Select
         'S_ErroBox "A Situação do boleto informado é " & Situacao, _
         '          "Tecle algo para continuar.", _
         '          "Validação de Boletos"
        
         
End Function

Private Function FSalvo(IDIntegracao As String)
        Dim BoletoSalvo As String
        BoletoSalvo = FConsultarBoleto(IDIntegracao)
        FVerificaSitucaoBoleto BoletoSalvo
End Function
Private Function FFalha(IDIntegracao As String) As Boolean
        Dim BoletoSalvo As String
        BoletoSalvo = FConsultarBoleto(IDIntegracao)
        If ErroBoleto <> "" Then
             S_ErroBox "Boleto com Falha ou Rejeitado: " & ErroBoleto, _
                       "Boleto será descartado", _
                       "Validação de Campos"
             DescartarBoletos (IDIntegracao)
             FFalha = False
        End If
        FFalha = True
End Function
Private Function FEmitido(IDIntegracao As String) As Boolean
        GerarProtocoloImpressao
        If EventosBoletos.txtProtocoloRetornoImpressaoLote.Text <> "" Then ImprimirLote
        FEmitido = True
End Function
Private Function FRegistrado(IDIntegracao As String) As Boolean
        'Dim BoletoRegistrado As String
        If ErroBoleto = "" Or ErroBoleto = "REGISTRADO, " Then
             BoletoRegistrado = FConsultarBoleto(IDIntegracao)
             If BoletoRegistrado = "REGISTRADO" Then
                GerarProtocoloImpressao
                If EventosBoletos.txtProtocoloRetornoImpressaoLote.Text <> "" Then ImprimirLote
                StoSaveBoleto
                FRegistrado = True
             End If
        Else
            S_ErroBox "Mensagem: " & ErroBoleto, _
                      "Atualize o campo Inicio Nosso Numero no cadastro do Banco.", _
                      "Validação de Campos"
             FRegistrado = False
             DescartarBoletos (IDIntegracao)
       End If
End Function
Private Function FLiquidado(IDIntegracao As String) As Boolean
            S_ErroBox "Boleto Liquidado: " & ErroBoleto, _
                      "Esse  boleto consta como liquidado no Banco de dados.", _
                      "Validação de Campos"
            FLiquidado = False
End Function
Private Function FBaixado(IDIntegracao As String) As Boolean
            S_ErroBox "Boleto Baixado: " & ErroBoleto, _
                      "Esse  boleto consta como Baixado no Banco de dados.", _
                      "Validação de Campos"
            FBaixado = False
End Function
Private Function FRetentativa(IDIntegracao As String)
      'verificar com o suporte
            S_ErroBox "Boleto com Falha na Inclusão: " & ErroBoleto, _
                      "Esse  boleto não foi Registrado.", _
                      "Validação de Campos"
            FRetentativa = False
End Function

Private Sub DadosBoleto()
        SToSave True
        Dim rstDadosBoleto As New ADODB.Recordset
        Dim cmdDadosBoleto As New ADODB.Command
        Dim axCep, AxCelular, AxTelefone As String
        GerouBoleto = False
        
        Set cmdDadosBoleto.ActiveConnection = CnnConexao
            cmdDadosBoleto.CommandText = "SP_ReturnDadosBoleto"
        Set rstDadosBoleto = cmdDadosBoleto.Execute(, IDOrcamento, adCmdStoredProc)
        With rstDadosBoleto
             If .RecordCount > 0 Then
                     If IsNull(!Convenio) Or IsNull(!ContaCorrente) Or IsNull(!Digito) Or IsNull(!NumeroBanco) Or IsNull(!Nome) Or IsNull(!CNPJ) Or IsNull(!InicioNossoNumero) Then
                          S_ErroBox "Faltam Informações Importantes para Gerar o boleto. ", _
                                    "Verifique o Dados no Cadastro de Bancos, como Conta Corrente, Digito, Convênio.", _
                                    "Validação de Campos"
                          FlagFaltamDadosBoleto = True
                          Exit Sub
                     End If
                      FlagFaltamDadosBoleto = False
                     If Not IsNull(!cep) Then axCep = F_OnlyNumbers(!cep)
                     If Not IsNull(!Celular) Then AxCelular = F_OnlyNumbers(!Celular)
                     If Not IsNull(!Telefone) Then AxTelefone = F_OnlyNumbers(!Telefone)
                     
                     
                     EventosBoletos.txtTx2.Text = "INCLUIRBOLETO" & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "CedenteContaNumero=" & F_OnlyNumbers(!ContaCorrente) & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "CedenteContaNumeroDV=" & F_OnlyNumbers(!Digito) & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "CedenteConvenioNumero=" & !Convenio & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "CedenteContaCodigoBanco=" & !NumeroBanco & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloDocEspecie=01" & vbNewLine
                     
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "SacadoEmail=" & !email & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "SacadoNome=" & !Nome & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "SacadoCPFCNPJ=" & F_OnlyNumbers(!CNPJ) & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "SacadoEnderecoCEP=" & axCep & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "SacadoCelular=" & Left(AxCelular, 20) & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "SacadoEnderecoNumero=" & !numero & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "SacadoEnderecoBairro=" & !Bairro & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "SacadoEnderecoCidade=" & !Cidade & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "SacadoEnderecoLogradouro=" & !Endereco & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "SacadoEnderecoPais=BRASIL" & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "SacadoEnderecoUF=" & !Estado & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "SacadoTelefone=" & Left(AxTelefone, 20) & vbNewLine
                     
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloNossoNumero=" & !InicioNossoNumero & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloNumeroDocumento=5" & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloDataVencimento=" & MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Row, 1) & vbNewLine
                    'EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloDataVencimento= 19/07/2023" & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloDataEmissao= " & Date & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloVariacaoCarteira=" & !Carteira & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloValor= 0,60" & vbNewLine
                    'EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloValor= 0,60" '& Replace(MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Row, 0), ".", "") & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloCodigoJuros " & "2" & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloValorJuros" & "2,00" & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloCodigoMulta" & "2" & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloDataMulta=" & MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Row, 1) & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloValorMultaTaxa" & "2,00" & vbNewLine

                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloDataJuros" & MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Row, 1) & vbNewLine
                    
                     
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloMensagem01=" & !InformacaoCaixa1 & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloMensagem02=" & !InformacaoCaixa2 & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloMensagem03=" & !InformacaoCaixa3 & vbNewLine
                     
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloInformacoesAdicionais=" & vbNewLine
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "TituloInstrucoes=" & vbNewLine
                     
                     EventosBoletos.txtTx2.Text = EventosBoletos.txtTx2.Text & "SALVARBOLETO" & vbNewLine
                     NossoNumero = !InicioNossoNumero
                    
            End If
       End With
 
End Sub

Private Sub GerarProtocoloImpressao()
        Dim ImprimirLoteList As spdRetImprimirLote
        Dim TipoImpressao As String
  
        TipoImpressao = "0"    'Impressão modo Normal
        
        Set ImprimirLoteList = FBoletoX.ImprimirLote(IDIntegracao, TipoImpressao)
        
        If (ImprimirLoteList.Protocolo <> "") Then
          EventosBoletos.txtProtocoloRetornoImpressaoLote.Text = ImprimirLoteList.Protocolo
        End If
        
        EventosBoletos.txtRetorno.Text = ""
        EventosBoletos.txtTx2.Text = ""
        
        EventosBoletos.txtRetorno.Text = ".:: Impressão em Lote::."
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine & "Mensagem : " & ImprimirLoteList.Mensagem
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine & "Status : " & ImprimirLoteList.status
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine & "Protocolo : " & ImprimirLoteList.status
        
        
        If (ImprimirLoteList.status = "ERRO") Then
          EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine & "ErroClasse : " & ImprimirLoteList.ErroClasse
        End If
  
        EventosBoletos.txtProtocoloRetornoImpressaoLote.Text = ImprimirLoteList.Protocolo
  
End Sub
Private Sub ImprimirLote()
Dim Impressao As spdRetConsultarLoteImpressao
  
  EventosBoletos.txtRetorno.Text = ""
  EventosBoletos.txtTx2.Text = ""
  
  Set Impressao = FBoletoX.ConsultarLoteImpressao(EventosBoletos.txtProtocoloRetornoImpressaoLote.Text, "")
  
  EventosBoletos.txtRetorno.Text = ".:: Impressão em Lote::."
  EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine & "Mensagem : " & Impressao.Mensagem
  EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine & "Status : " & Impressao.status
  
  If (Impressao.status = "ERRO") Then
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "ErroClasse: " & Impressao.ErroClasse
  End If
  
  EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine
End Sub
Private Function FConsultarBoleto(IDIntegracao) As String
   
        Dim ConsultarList As BoletoX.spdRetConsultarLista
        Dim ConsultarItem As BoletoX.spdRetConsultarTituloItem
        Dim i As Integer
        Dim j As Integer
        Set ConsultarList = FBoletoX.Consultar(IDIntegracao)
        
        EventosBoletos.txtRetorno.Text = ".:: Consultar Título ::."
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine & "Mensagem : " & ConsultarList.Mensagem
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine & "Status : " & ConsultarList.status
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine

        Set ConsultarItem = ConsultarList.Item(0)
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "ITEM: 1" & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "IdIntegracao: " & ConsultarItem.IDIntegracao & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Situacao: " + ConsultarItem.Situacao & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Motivo: " + ConsultarItem.Motivo & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine
        ErroBoleto = ConsultarItem.Situacao & ", " & ConsultarItem.Motivo

        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "CEDENTE:" & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Agencia: " + ConsultarItem.CedenteAgencia & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "AgenciaDV: " + ConsultarItem.CedenteAgenciaDV & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Código Banco: " + ConsultarItem.CedenteCodigoBanco & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Carteira: " + ConsultarItem.CedenteCarteira & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Conta: " + ConsultarItem.CedenteCarteira & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Numero Convênio: " + ConsultarItem.CedenteNumeroConvenio & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine

        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "SACADO:" & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "CPFCNPJ: " + ConsultarItem.SacadoCPFCNPJ & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Nome: " + ConsultarItem.SacadoNome & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Telefone: " + ConsultarItem.SacadoTelefone & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Email: " + ConsultarItem.SacadoEmail & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Endereço Número: " + ConsultarItem.SacadoEnderecoNumero & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Endereço Bairro: " + ConsultarItem.SacadoEnderecoBairro & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Endereço CEP: " + ConsultarItem.SacadoEnderecoCEP & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Endereço Cidade: " + ConsultarItem.SacadoEnderecoCidade & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Endereço Complemento: " + ConsultarItem.SacadoEnderecoComplemento & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Endereço Logradouro: " + ConsultarItem.SacadoEnderecoLogradouro & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Endereço País: " + ConsultarItem.SacadoEnderecoPais & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Endereço UF: " + ConsultarItem.SacadoEnderecoUF & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine

        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "TÍTULO:" & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Número Documento: " + ConsultarItem.TituloNumeroDocumento & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Origem Documento: " + ConsultarItem.TituloOrigemDocumento & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Nosso Número: " + ConsultarItem.TituloNossoNumero & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Data Emissão: " + ConsultarItem.TituloDataEmissao & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Data Vencimento: " + ConsultarItem.TituloDataVencimento & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Data Desconto: " + CStr(ConsultarItem.TituloDataDesconto) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Valor Desconto: " + CStr(ConsultarItem.TituloValorDesconto) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Valor Juros: " + CStr(ConsultarItem.TituloValorJuros) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Prazo Protesto: " + ConsultarItem.TituloPrazoProtesto & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Mensagem 1: " + ConsultarItem.TituloMensagem01 & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Mensagem 2: " + ConsultarItem.TituloMensagem02 & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Mensagem 3: " + ConsultarItem.TituloMensagem03 & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Valor: " + CStr(ConsultarItem.TituloValor) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Data Crédito: " + ConsultarItem.PagamentoDataCredito & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Título Pago: " + CStr(ConsultarItem.PagamentoRealizado) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Valor Crédito: " + CStr(ConsultarItem.PagamentoValorCredito) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Valor Outros Acréscimos: " + CStr(ConsultarItem.TituloValorOutrosAcrescimos) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Valor Pago: " + CStr(ConsultarItem.PagamentoValorPago) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Valor Taxa Cobrança: " + CStr(ConsultarItem.PagamentoValorTaxaCobranca) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Valor Abatimento: " + CStr(ConsultarItem.TituloValorAbatimento) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Valor Outras Despesas: " + CStr(ConsultarItem.PagamentoValorOutrasDespesas) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Valor IOF: " + CStr(ConsultarItem.PagamentoValorIOF) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Data Pagamento: " + ConsultarItem.PagamentoData & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Valor Outros Créditos: " + CStr(ConsultarItem.PagamentoValorOutrosCreditos) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Pagamento Valor Desconto: " + CStr(ConsultarItem.PagamentoValorDesconto) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Pagamento Valor Acréscimos: " + CStr(ConsultarItem.PagamentoValorAcrescimos) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Pagamento Valor Abatimento: " + CStr(ConsultarItem.PagamentoValorAbatimento) & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Impressão Visualizada: " + CStr(ConsultarItem.ImpressaoVisualizada) & vbNewLine

        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "OCORRÊNCIAS:" & vbNewLine
        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine

        EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine

        If ConsultarItem.TituloOcorrencias.Count > 0 Then
            EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "OCORRÊNCIAS:" & vbNewLine

            For j = 0 To ConsultarItem.TituloOcorrencias.Count - 1
                EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "  Código: " & ConsultarItem.TituloOcorrencias.Item(j).Codigo 'Código da ocorrência
                EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & " - " & ConsultarItem.TituloOcorrencias.Item(j).Mensagem & vbNewLine  'Mensagem de ocorrência
            Next j

            EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine

        End If

        ConsultarList.PaginaSeguinte
        If ConsultarItem.Situacao = "FALHA" Then
            S_ErroBox "Houve um erro ao gerar o boleto.", _
                      "Retorno: " & ErroBoleto, _
                      "Validação de Campos"
             ErroBoleto = ConsultarItem.Situacao
             Exit Function
        End If
     
       FConsultarBoleto = ConsultarItem.Situacao
End Function

Private Sub DescartarBoletos(IDIntegracao As String)

    Dim DescarteList As BoletoX.spdRetDescartarLista
    Dim DescarteItem As BoletoX.spdRetDescartarTituloItem
    
    Set DescarteList = FBoletoX.Descartar(IDIntegracao)
    
    EventosBoletos.txtRetorno.Text = ""
'    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & ".:: Descartar ::." & vbNewLine
'    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Mensagem: " & DescarteList.Mensagem & vbNewLine
'    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Status: " & DescarteList.status & vbNewLine
  
    If (DescarteList.status = "ERRO") Then
         EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "ErroClasse: " & DescarteList.ErroClasse
    End If
  
    Set DescarteItem = DescarteList.Item(0)
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Item: 1" & vbNewLine
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "IdIntegracao: " & DescarteItem.IDIntegracao & vbNewLine
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "Erro: " & DescarteItem.Erro & vbNewLine
    EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & "ErroClasse: " & DescarteItem.ErroClasse & vbNewLine
  
End Sub

