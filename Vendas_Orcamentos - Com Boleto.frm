VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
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
   Begin VB.Frame FrameCancelamento 
      Height          =   8175
      Left            =   0
      TabIndex        =   0
      Top             =   8800
      Visible         =   0   'False
      Width           =   17175
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   34
         Left            =   9600
         TabIndex        =   1
         ToolTipText     =   "Cancelar Fatura"
         Top             =   1920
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
         Picture         =   "Vendas_Orcamentos.frx":0C9A
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   35
         Left            =   5160
         TabIndex        =   2
         ToolTipText     =   "Cancelar Pedido"
         Top             =   1920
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
         Picture         =   "Vendas_Orcamentos.frx":0E98
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   36
         Left            =   7320
         TabIndex        =   3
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
         Picture         =   "Vendas_Orcamentos.frx":108B
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin VB.PictureBox CommandButtonRodape 
         Height          =   495
         Index           =   2
         Left            =   0
         ScaleHeight     =   435
         ScaleWidth      =   2115
         TabIndex        =   227
         ToolTipText     =   "Números de registro atuais no banco de dados."
         Top             =   12120
         Width           =   2175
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
         TabIndex        =   4
         Top             =   720
         Width           =   6045
      End
   End
   Begin VB.Frame FrameEncerrarContrato 
      Height          =   8775
      Left            =   0
      TabIndex        =   212
      Top             =   8800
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
         TabIndex        =   216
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
         TabIndex        =   215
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
         TabIndex        =   214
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
         TabIndex        =   213
         Tag             =   "C"
         Top             =   840
         Width           =   1935
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   18
         Left            =   12000
         TabIndex        =   217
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
         Left            =   9120
         TabIndex        =   218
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
      Begin rdActiveDate.ActiveDate ActDataEncerramentoContrato 
         Height          =   315
         Left            =   4080
         TabIndex        =   219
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
         TabIndex        =   220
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
         Index           =   37
         Left            =   6120
         TabIndex        =   221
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
         TabIndex        =   226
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
         TabIndex        =   225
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
         TabIndex        =   224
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
         TabIndex        =   223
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
         TabIndex        =   222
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
      TabIndex        =   191
      Top             =   10200
      Visible         =   0   'False
      Width           =   10575
      Begin VB.CommandButton butCepObra 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   3000
         Picture         =   "Vendas_Orcamentos.frx":1842
         Style           =   1  'Graphical
         TabIndex        =   230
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
         TabIndex        =   199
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
         TabIndex        =   198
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
         TabIndex        =   197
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
         TabIndex        =   196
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
         TabIndex        =   195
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
         TabIndex        =   194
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
         TabIndex        =   193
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
         TabIndex        =   192
         Tag             =   "C"
         ToolTipText     =   "Informe o Nome da Obra"
         Top             =   840
         Width           =   5895
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   22
         Left            =   8760
         TabIndex        =   200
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
         Left            =   6600
         TabIndex        =   201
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
      Begin MSMask.MaskEdBox MasCepObra 
         Height          =   300
         Left            =   1755
         TabIndex        =   202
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
         TabIndex        =   211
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
         TabIndex        =   210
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
         TabIndex        =   209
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
         TabIndex        =   208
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
         TabIndex        =   207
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
         TabIndex        =   206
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
         TabIndex        =   205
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
         TabIndex        =   204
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
         TabIndex        =   203
         Top             =   840
         Width           =   630
      End
   End
   Begin VB.Frame FrameGerarDuplicata 
      Height          =   8175
      Left            =   0
      TabIndex        =   184
      Top             =   8500
      Visible         =   0   'False
      Width           =   17175
      Begin VB.TextBox txtDescricaoFatura 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   1500
         Left            =   3480
         MultiLine       =   -1  'True
         TabIndex        =   185
         Tag             =   "C"
         Top             =   6120
         Width           =   8895
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   31
         Left            =   9480
         TabIndex        =   186
         ToolTipText     =   "Gerar Recibo"
         Top             =   2040
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
         Caption         =   "Gerar Recibo - PF"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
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
         TabIndex        =   187
         ToolTipText     =   "Gerar Fatura "
         Top             =   2040
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "Gerar Fatura - PJ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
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
         TabIndex        =   188
         ToolTipText     =   "Sair Sem Gerar Fatura"
         Top             =   4560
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
         TabIndex        =   190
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
         TabIndex        =   189
         Top             =   720
         Width           =   6045
      End
   End
   Begin VB.Frame FrameRenovacao 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   9135
      Left            =   0
      TabIndex        =   167
      Top             =   10500
      Visible         =   0   'False
      Width           =   17175
      Begin VB.TextBox txtObraRenovacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   3240
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   172
         ToolTipText     =   "Obra "
         Top             =   2160
         Width           =   7095
      End
      Begin VB.TextBox txtClienteRenovacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   3240
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   171
         ToolTipText     =   "Cliente"
         Top             =   1680
         Width           =   7095
      End
      Begin VB.TextBox txtDiasRenovacao 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   6480
         MaxLength       =   20
         TabIndex        =   170
         ToolTipText     =   "Dias para"
         Top             =   2640
         Width           =   735
      End
      Begin VB.TextBox txtVencimentoRenovacao 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   9120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   169
         ToolTipText     =   "Vencimento da Locação"
         Top             =   2640
         Width           =   1215
      End
      Begin VB.TextBox txtContratoRenovar 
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
         Left            =   3240
         MaxLength       =   15
         TabIndex        =   168
         Tag             =   "C"
         ToolTipText     =   "Informe o Contrato"
         Top             =   1200
         Width           =   1455
      End
      Begin rdActiveDate.ActiveDate actDataInicioRenovacao 
         Height          =   315
         Left            =   3240
         TabIndex        =   173
         ToolTipText     =   "Data de Inicio do Contrato"
         Top             =   2640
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridRenovacao 
         Height          =   2295
         Left            =   3120
         TabIndex        =   174
         ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
         Top             =   3240
         Width           =   10380
         _ExtentX        =   18309
         _ExtentY        =   4048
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
         Height          =   855
         Index           =   20
         Left            =   8040
         TabIndex        =   175
         ToolTipText     =   "Não Renovar o Contrato"
         Top             =   5760
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1508
         Caption         =   "Não Renovar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":3EDF
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   21
         Left            =   4920
         TabIndex        =   176
         ToolTipText     =   "Renovar o Contrato"
         Top             =   5760
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1508
         Caption         =   "Confirmar Renovação"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Orcamentos.frx":40C6
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin VB.Image Image1 
         Height          =   720
         Left            =   360
         Picture         =   "Vendas_Orcamentos.frx":42A5
         Top             =   480
         Width           =   720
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
         Index           =   33
         Left            =   2640
         TabIndex        =   183
         Top             =   2160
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
         Index           =   32
         Left            =   2430
         TabIndex        =   182
         Top             =   1680
         Width           =   765
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Data de Inicio:"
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
         Left            =   1725
         TabIndex        =   181
         Top             =   2640
         Width           =   1470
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
         Index           =   5
         Left            =   5880
         TabIndex        =   180
         Top             =   2640
         Width           =   495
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
         Index           =   31
         Left            =   7560
         TabIndex        =   179
         Top             =   2640
         Width           =   1530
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
         Index           =   30
         Left            =   2235
         TabIndex        =   178
         Top             =   1200
         Width           =   960
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Renovação de Contrato"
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
         Index           =   1
         Left            =   5040
         TabIndex        =   177
         Top             =   360
         Width           =   6405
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
      TabIndex        =   139
      Top             =   8500
      Visible         =   0   'False
      Width           =   12495
      Begin VB.CommandButton butCep 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   3000
         Picture         =   "Vendas_Orcamentos.frx":9A87
         Style           =   1  'Graphical
         TabIndex        =   229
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
         TabIndex        =   150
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
         TabIndex        =   149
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
         TabIndex        =   148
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
         TabIndex        =   147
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
         TabIndex        =   146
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
         TabIndex        =   145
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
         TabIndex        =   144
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
         TabIndex        =   143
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
         TabIndex        =   142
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
         TabIndex        =   141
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
         TabIndex        =   140
         ToolTipText     =   "Informe o Estado do Cliente"
         Top             =   2640
         Width           =   735
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   24
         Left            =   8880
         TabIndex        =   151
         ToolTipText     =   "Sair do Cadastro Rapido de Cliente"
         Top             =   3720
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
         Picture         =   "Vendas_Orcamentos.frx":B781
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   25
         Left            =   6720
         TabIndex        =   152
         ToolTipText     =   "Gravar Cliente"
         Top             =   3720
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
         Picture         =   "Vendas_Orcamentos.frx":B973
         BackColor       =   14215660
      End
      Begin MSMask.MaskEdBox MaskCepCliente 
         Height          =   300
         Left            =   1755
         TabIndex        =   153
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
         TabIndex        =   165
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
         TabIndex        =   164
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
         TabIndex        =   163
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
         TabIndex        =   162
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
         TabIndex        =   161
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
         TabIndex        =   160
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
         TabIndex        =   159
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
         TabIndex        =   158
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
         TabIndex        =   157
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
         TabIndex        =   156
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
         TabIndex        =   155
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
         TabIndex        =   154
         Top             =   2640
         Width           =   765
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7815
      Left            =   15600
      ScaleHeight     =   7815
      ScaleWidth      =   1455
      TabIndex        =   75
      Top             =   120
      Width           =   1455
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   960
         TabIndex        =   76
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
         Picture         =   "Vendas_Orcamentos.frx":BB52
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   960
         TabIndex        =   77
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
         Picture         =   "Vendas_Orcamentos.frx":BD2A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   78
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
         Picture         =   "Vendas_Orcamentos.frx":BF33
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   79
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
         Picture         =   "Vendas_Orcamentos.frx":C130
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   80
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
         Picture         =   "Vendas_Orcamentos.frx":C339
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   81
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
         Picture         =   "Vendas_Orcamentos.frx":C520
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   82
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
         Picture         =   "Vendas_Orcamentos.frx":C6AB
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   83
         ToolTipText     =   "Sair do Pedido"
         Top             =   7080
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
         Picture         =   "Vendas_Orcamentos.frx":C890
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   84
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
         Picture         =   "Vendas_Orcamentos.frx":CA84
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   85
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
         Picture         =   "Vendas_Orcamentos.frx":CC90
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   10
         Left            =   0
         TabIndex        =   86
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
         Picture         =   "Vendas_Orcamentos.frx":CE6A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   17
         Left            =   0
         TabIndex        =   87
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
         Picture         =   "Vendas_Orcamentos.frx":D053
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   12
         Left            =   0
         TabIndex        =   88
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
         Picture         =   "Vendas_Orcamentos.frx":D252
         BackColor       =   14215660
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
      TabIndex        =   74
      Top             =   7920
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
      Left            =   2040
      MaxLength       =   20
      TabIndex        =   73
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
      TabIndex        =   72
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
      TabIndex        =   71
      Top             =   7920
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   8055
      Left            =   13080
      TabIndex        =   50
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
         TabIndex        =   52
         ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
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
         TabIndex        =   51
         ToolTipText     =   "Situação do Pedido"
         Top             =   240
         Width           =   2055
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridUltimosOrcamentos 
         Height          =   2145
         Left            =   0
         TabIndex        =   53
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
         TabIndex        =   228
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
         TabIndex        =   70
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
         TabIndex        =   69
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
         TabIndex        =   68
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
         TabIndex        =   67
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
         TabIndex        =   66
         Top             =   2760
         Width           =   1710
      End
      Begin VB.Line Line3 
         X1              =   0
         X2              =   2280
         Y1              =   2760
         Y2              =   2760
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
         TabIndex        =   65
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
         TabIndex        =   64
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
         TabIndex        =   63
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
         TabIndex        =   62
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
         TabIndex        =   61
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
         TabIndex        =   60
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
         TabIndex        =   59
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
         TabIndex        =   58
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
         TabIndex        =   57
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
         TabIndex        =   56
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
         TabIndex        =   55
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
         TabIndex        =   54
         Top             =   7200
         Width           =   2010
      End
   End
   Begin VB.Frame FrameOrcamento 
      Height          =   3135
      Index           =   0
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   12975
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   8280
         Picture         =   "Vendas_Orcamentos.frx":D45B
         Style           =   1  'Graphical
         TabIndex        =   232
         ToolTipText     =   "Pesquisa de Clientes"
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   8280
         Picture         =   "Vendas_Orcamentos.frx":F82D
         Style           =   1  'Graphical
         TabIndex        =   28
         ToolTipText     =   "Carrega todas as Obras"
         Top             =   1320
         Width           =   375
      End
      Begin VB.TextBox txtNumero 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8400
         MaxLength       =   15
         TabIndex        =   27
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
         TabIndex        =   26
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
         TabIndex        =   25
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
         TabIndex        =   24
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
         TabIndex        =   23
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
         TabIndex        =   22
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
         TabIndex        =   21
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
         TabIndex        =   20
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
         TabIndex        =   19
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
         TabIndex        =   18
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
         TabIndex        =   17
         Tag             =   "C"
         Top             =   960
         Width           =   2415
      End
      Begin VB.Frame FrameFatura 
         Caption         =   "Fatura"
         ForeColor       =   &H00808080&
         Height          =   855
         Left            =   9720
         TabIndex        =   13
         Top             =   1080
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
            TabIndex        =   15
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
            TabIndex        =   14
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
            TabIndex        =   16
            Top             =   360
            Width           =   480
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Nota Fiscal"
         ForeColor       =   &H00808080&
         Height          =   855
         Left            =   9720
         TabIndex        =   9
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
            TabIndex        =   11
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
            TabIndex        =   10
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
            TabIndex        =   12
            Top             =   360
            Width           =   480
         End
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   3
         Left            =   7845
         Picture         =   "Vendas_Orcamentos.frx":11BFF
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Cadastro Rápido de Obras"
         Top             =   1320
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   2
         Left            =   7845
         Picture         =   "Vendas_Orcamentos.frx":13FD1
         Style           =   1  'Graphical
         TabIndex        =   7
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
         TabIndex        =   6
         ToolTipText     =   "Desconto Geral"
         Top             =   2760
         Width           =   1095
      End
      Begin SimpleCombo.Combo comboCliente 
         Height          =   315
         Left            =   1080
         TabIndex        =   29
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
         TabIndex        =   30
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
         TabIndex        =   31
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
         TabIndex        =   32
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
         TabIndex        =   33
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
         TabIndex        =   49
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
         TabIndex        =   48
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
         TabIndex        =   47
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
         TabIndex        =   46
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
         TabIndex        =   45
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
         TabIndex        =   44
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
         TabIndex        =   43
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
         TabIndex        =   42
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
         TabIndex        =   41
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
         TabIndex        =   40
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
         TabIndex        =   39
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
         TabIndex        =   38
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
         TabIndex        =   37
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
         TabIndex        =   36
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
         TabIndex        =   35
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
         TabIndex        =   34
         Top             =   2040
         Width           =   780
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4815
      Left            =   0
      TabIndex        =   89
      Top             =   3240
      Width           =   13005
      _ExtentX        =   22939
      _ExtentY        =   8493
      _Version        =   393216
      TabHeight       =   520
      BackColor       =   -2147483634
      ForeColor       =   8421504
      TabCaption(0)   =   "Equipamentos"
      TabPicture(0)   =   "Vendas_Orcamentos.frx":163A3
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "LabelOrcamento(7)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "LabelOrcamento(0)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "MSHFlexGridAcessorios"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "MSHFlexGridOrcamento"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "ComboPatrimonios"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "FrameDevolvido"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).ControlCount=   6
      TabCaption(1)   =   "Condições de Pagamento"
      TabPicture(1)   =   "Vendas_Orcamentos.frx":163BF
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "txtCondicoesPagamento"
      Tab(1).Control(1)=   "MSHFlexGridPagamento"
      Tab(1).Control(2)=   "mcroundbuttonMenu(13)"
      Tab(1).Control(3)=   "mcroundbuttonMenu(14)"
      Tab(1).Control(4)=   "ComboSubGrupo"
      Tab(1).Control(5)=   "ComboNaturezaOperacao"
      Tab(1).Control(6)=   "ComboBanco"
      Tab(1).Control(7)=   "mcroundbuttonMenu(26)"
      Tab(1).Control(8)=   "ComboFormaPagamento"
      Tab(1).Control(9)=   "LabelOrcamento(38)"
      Tab(1).Control(10)=   "LabelEstoque(8)"
      Tab(1).Control(11)=   "LabelEstoque(4)"
      Tab(1).Control(12)=   "LabelEstoque(7)"
      Tab(1).Control(13)=   "LabelOrcamento(20)"
      Tab(1).Control(14)=   "LabelOrcamento(16)"
      Tab(1).ControlCount=   15
      TabCaption(2)   =   "Frete Obra"
      TabPicture(2)   =   "Vendas_Orcamentos.frx":163DB
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame4"
      Tab(2).ControlCount=   1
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
         Left            =   8520
         TabIndex        =   114
         Top             =   720
         Visible         =   0   'False
         Width           =   4335
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridDevolvido 
            Height          =   1455
            Left            =   120
            TabIndex        =   115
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
         Left            =   -69720
         MaxLength       =   20
         TabIndex        =   113
         ToolTipText     =   "Condições de Pagamento"
         Top             =   600
         Width           =   3255
      End
      Begin VB.Frame Frame4 
         Height          =   4215
         Left            =   -74880
         TabIndex        =   90
         Top             =   360
         Width           =   12735
         Begin VB.TextBox txtPedidoCliente 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   9000
            MaxLength       =   15
            TabIndex        =   102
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
            TabIndex        =   101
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
            TabIndex        =   100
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
            TabIndex        =   97
            Top             =   240
            Visible         =   0   'False
            Width           =   3135
            Begin VB.OptionButton OptSeguro 
               Caption         =   "Sim"
               ForeColor       =   &H80000001&
               Height          =   255
               Index           =   1
               Left            =   2160
               TabIndex        =   99
               Top             =   240
               Width           =   615
            End
            Begin VB.OptionButton OptSeguro 
               Caption         =   "Não"
               ForeColor       =   &H00808080&
               Height          =   315
               Index           =   0
               Left            =   1320
               TabIndex        =   98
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
            TabIndex        =   94
            Top             =   240
            Visible         =   0   'False
            Width           =   3135
            Begin VB.OptionButton OptFrete 
               Caption         =   "Destinatário"
               ForeColor       =   &H00808080&
               Height          =   315
               Index           =   0
               Left            =   120
               TabIndex        =   96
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
               TabIndex        =   95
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
            TabIndex        =   93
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
            TabIndex        =   92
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
            TabIndex        =   91
            ToolTipText     =   "Valor do Frete"
            Top             =   1320
            Width           =   1665
         End
         Begin rdActiveDate.ActiveDate ActDataEntrega 
            Height          =   315
            Left            =   1920
            TabIndex        =   103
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
            TabIndex        =   104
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
            TabIndex        =   112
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
            TabIndex        =   111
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
            TabIndex        =   110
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
            TabIndex        =   109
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
            TabIndex        =   108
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
            TabIndex        =   107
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
            TabIndex        =   106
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
            TabIndex        =   105
            Top             =   600
            Width           =   1710
         End
      End
      Begin SimpleCombo.Combo ComboPatrimonios 
         Height          =   315
         Left            =   120
         TabIndex        =   116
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
         Left            =   120
         TabIndex        =   117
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
         Left            =   120
         TabIndex        =   118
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
         Left            =   -70920
         TabIndex        =   119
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   13
         Left            =   -71280
         TabIndex        =   120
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
         Picture         =   "Vendas_Orcamentos.frx":163F7
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   14
         Left            =   -68400
         TabIndex        =   121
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
         Picture         =   "Vendas_Orcamentos.frx":165E0
         BackColor       =   14215660
      End
      Begin SimpleCombo.Combo ComboSubGrupo 
         Height          =   315
         Left            =   -69720
         TabIndex        =   122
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
         Left            =   -69720
         TabIndex        =   123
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
         Left            =   -69720
         TabIndex        =   124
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   26
         Left            =   -65760
         TabIndex        =   125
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
         Picture         =   "Vendas_Orcamentos.frx":167E6
         BackColor       =   14215660
      End
      Begin SimpleCombo.Combo ComboFormaPagamento 
         Height          =   315
         Left            =   -69720
         TabIndex        =   233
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
         Left            =   -71925
         TabIndex        =   235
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
         Left            =   -70440
         TabIndex        =   132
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
         Left            =   -71280
         TabIndex        =   131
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
         Left            =   -71970
         TabIndex        =   130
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
         Left            =   -66240
         TabIndex        =   129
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
         Left            =   -72330
         TabIndex        =   128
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
         Left            =   600
         TabIndex        =   127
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
         Left            =   720
         TabIndex        =   126
         Top             =   2880
         Width           =   11400
      End
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   15
      Left            =   120
      TabIndex        =   133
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
      Picture         =   "Vendas_Orcamentos.frx":16998
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   16
      Left            =   2040
      TabIndex        =   134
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
      Picture         =   "Vendas_Orcamentos.frx":16BA1
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   11
      Left            =   3960
      TabIndex        =   135
      ToolTipText     =   "Imprime Contrato"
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
      Picture         =   "Vendas_Orcamentos.frx":16DB3
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   27
      Left            =   5880
      TabIndex        =   136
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
      Picture         =   "Vendas_Orcamentos.frx":16FA0
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   15120
      TabIndex        =   231
      Top             =   8280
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
      Picture         =   "Vendas_Orcamentos.frx":171D1
      BackColor       =   16761024
      ForeColor       =   16764879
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
      TabIndex        =   234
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
      TabIndex        =   138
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
      TabIndex        =   137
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
Dim sqlOrcamento, IncluirFatura As String
Dim sqlOrcamentoEquipamento As String
Dim sqlOrcamentoAcessorio As String
Dim IDOrcamento As Long
Dim IDObra As Long
Dim FlagEquipamentoValor As Boolean
Dim axDescricaoUnicaFatura As Boolean
Dim FlagAcessorio As Boolean
Dim CountLine As Long
Dim CountForColors As Integer
Dim CountForItens As Integer
Dim VersaoWin As String
Dim axUltimaFatura As Long
Dim GerouFatura As Boolean
Dim aDiaFatura() As Integer
Dim LiUltimosOrcamentosID  As ListItem
Dim WhereIm As Boolean
Dim WhereAcessorios As Boolean
Dim axControlarEstoque As Boolean
Dim DadosCliente As String
Dim Erro As String
Dim DataBase As Date
Dim CountDetalhes As Integer
Dim FatorVencimento  As String
Dim ValorAtual As Double
Dim ValorBoleto As String
Dim ValorBoletoCodigoBarra As String
Dim Agencia As String
Dim Carteira As String
Dim ContaCorrente As String
Dim NossoNumero As Long
Dim NomeCliente As String
Dim InformacaoCaixa As String
Dim CNPJ As String
Dim IE As String
Dim Endereco As String
Dim numero As String
Dim Complemento As String
Dim cep As String
Dim Cidade As String
Dim Bairro As String
Dim Estado As String
Dim TipoFaturaFinanceiro As String
Dim TipoGerarFatura As String
Dim sqlUltimaFatura As String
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
Dim FlagPrazoLocacaoInclusive As Boolean
Dim FlagClienteBloqueado As Boolean

'Boletos
Dim objBoleto As BoletoDLL.cBoleto
Dim iRetorno As Boolean, xRetorno As String
Dim bolAgenciaCedente As String, bolNossoNumero As String, bolLinhaDigitavel As String, bolCodigoBarras As String
Dim BoletoNumDocumento() As String, BoletoNossoNumero() As String, BoletoDataDocumento() As String, BoletoVencimento() As String, BoletoValor() As String, BoletoAcrescimo() As String, BoletoMensagem() As String, BoletoInstrucao1() As String, BoletoInstrucao2() As String
Dim BoletoJurosDia() As String, BoletoDesconto() As String, BoletoParcela() As String, BoletoParcelaTotal() As String, BoletoDataJurosMora() As String, BoletoTipoOcorrencia() As String, BoletoTipoMulta() As String, BoletoMulta() As String, BoletoCarteira() As String
Dim SacadoCNPJCPF() As String, SacadoRazaoSocial() As String, SacadoEndereco() As String, SacadoEnderecoNumero() As String, SacadoComplemento() As String, SacadoBairro() As String, SacadoCidade() As String, SacadoCEP() As String, SacadoUF() As String, SacadoEmail() As String, SacadoAvalista() As String
Dim CedenteCodigoBanco As String, CedenteAgencia As String, CedenteAgenciaDV As String, CedenteConta As String, CedenteContaDV As String, CedenteCarteira As String, CedenteConvenio As String
Dim CedenteCNPJCPF As String, CedenteNome As String, CedenteEndereco As String, CedenteNumero As String, CedenteBairro As String, CedenteCEP As String, CedenteCidade As String, CedenteUF As String
Dim ComplementoEmpresa As String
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
    Exportar = Exportar & comboCliente.id & ";"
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
                            Exportar = Exportar & !Patrimonio & ";"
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

    Retorno = FExportarRegistrosMobile(comboCliente.id, "Cliente")
      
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
Private Sub SConsisteRenovacao()
     
            Set cmdContratosLancados.ActiveConnection = CnnConexao
                cmdContratosLancados.CommandText = "SP_ReturnContratosRenovacao"
            Set rstContratosLancados = cmdContratosLancados.Execute(, Array(txtContratoRenovar.Text, actDataInicioRenovacao.Text), adCmdStoredProc)
            With rstContratosLancados
                If .RecordCount > 0 Then
                    .MoveFirst
                Else
                    S_ErroBox "Não foi encontrado o Contrato Informado para renovação.", _
                              "Renovação cancelada.", _
                              "Validação de Campos"
                    Exit Sub
                End If
           End With
End Sub
Private Sub StoAbrirTabelasAuxiliares()
On Error GoTo ErrorAbrirTabelas

        Let sqlOrcamentoEquipamento = "Select * From Vendas_OrcamentosEquipamento " & _
                                      "Where (((Vendas_OrcamentosEquipamento.FlagExclusao)=False) and ((Vendas_OrcamentosEquipamento.ID_Empresa)=" & EmpresaID & "))"
        Set rstOrcamentoEquipamento = CreateObject("ADODB.RecordSet")
        Set rstOrcamentoEquipamento.ActiveConnection = CnnConexao
            rstOrcamentoEquipamento.Open sqlOrcamentoEquipamento, , adOpenKeyset, adCmdTable
        
        Let sqlOrcamentoAcessorio = "Select * From Vendas_OrcamentosAcessorios " & _
                                     "Where (((Vendas_OrcamentosAcessorios.FlagExclusao)=False) and ((Vendas_OrcamentosAcessorios.ID_Empresa)=" & EmpresaID & "))"

        Set rstOrcamentoAcessorios = CreateObject("ADODB.RecordSet")
        Set rstOrcamentoAcessorios.ActiveConnection = CnnConexao
             rstOrcamentoAcessorios.Open sqlOrcamentoAcessorio, , adOpenKeyset, adCmdTable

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
          Set rstVerificaClienteBloqueado = cmdVerificaClienteBloqueado.Execute(, comboCliente.id, adCmdStoredProc)
          With rstVerificaClienteBloqueado
               If .RecordCount > 0 Then
                  Do While Not .EOF
                      If !ID_Situacao = 2 Then
                            MsgBox "Cliente Bloqueado. Motivo " & !Motivo, vbExclamation + vbOKOnly, "Cliente com Bloqueio"
                            FlagClienteBloqueado = True
                            comboCliente.id = 0
                            comboCliente.SetFocus
                            Exit Sub
                      End If
                      .MoveNext
                  Loop
               End If
          End With
End Sub


Private Sub SCorPelaRequisicaoAcessorio()
         Dim CountForAcessorio As Integer
         
         With MSHFlexGridAcessorios
              For CountForAcessorio = 1 To .Rows - 1
                  If .TextMatrix(CountForAcessorio, 1) <> vbNullString Then
                    If .TextMatrix(CountForAcessorio, 10) > 0 Then
                          For CountForColors = 1 To .Cols - 1
                              .Row = CountForAcessorio
                              .Col = CountForColors
                              '.CellBackColor = vbRed
                              .CellFontBold = True
                              .CellForeColor = vbRed
                          Next
                       Else
                          For CountForColors = 1 To .Cols - 1
                              .Row = CountForAcessorio
                              .Col = CountForColors
                              .CellFontBold = False
                              .CellBackColor = &HE0E0E0
                          Next
                       End If
                   End If
              Next
         End With
End Sub

Private Sub SCorPelaRequisicaoItens()
         'Muda a cor dos Equipamentos Devolvidos
         Dim CountForItens As Integer
         Dim CountForColors As Integer
         With MSHFlexGridOrcamento
              For CountForItens = 1 To .Rows - 1
                  If .TextMatrix(CountForItens, 1) <> vbNullString Then
                        If .TextMatrix(CountForItens, 11) <> "" Then
                                If .TextMatrix(CountForItens, 11) > 0 Then
                                   For CountForColors = 1 To .Cols - 1
                                       .Row = CountForItens
                                       .Col = CountForColors
                                       .CellForeColor = vbRed
                                   Next
                                Else
                                   For CountForColors = 1 To .Cols - 1
                                       .Row = CountForItens
                                       .Col = CountForColors
                                       .CellBackColor = &HE0E0E0      'RGB(255, 223, 85)
                                   Next
                                End If
                          Else
                                   For CountForColors = 1 To .Cols - 1
                                       .Row = CountForItens
                                       .Col = CountForColors
                                       .CellBackColor = &HE0E0E0       'RGB(255, 223, 85)
                                   Next
                          End If
                                
                  End If
              Next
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
Private Sub SContratosLancados(argContrato As String)
         
        On Error GoTo erroContratosLancados

         If Len(Trim(txtContratoRenovar.Text)) = 0 Then
                S_ErroBox "Não foi informado o Contrato a ser renovado.", _
                          "Informe o contrato.", _
                          "Consistencia de Dados..."
                Exit Sub
          End If
          
          SGradeRenovacaoContratos
        
          Set cmdContratosLancados.ActiveConnection = CnnConexao
              cmdContratosLancados.CommandText = "SP_ReturnContratosRenovacao"
          Set rstContratosLancados = cmdContratosLancados.Execute(, txtContratoRenovar.Text, adCmdStoredProc)
          With rstContratosLancados
               If .RecordCount > 0 Then
                     txtClienteRenovacao.Text = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                     txtObraRenovacao.Text = IIf(IsNull(!Obra), vbNullString, !Obra)
                     .MoveFirst
                     Do While Not .EOF
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 0) = !ID_Orcamento
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 1) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 2) = IIf(IsNull(!DataInicioContrato), vbNullString, !DataInicioContrato)
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 3) = IIf(IsNull(!DiasContrato), vbNullString, !DiasContrato)
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 4) = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 5) = IIf(IsNull(!NumeroFatura), vbNullString, !NumeroFatura)
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 6) = IIf(IsNull(!DataFatura), vbNullString, !DataFatura)
                            MSHFlexGridRenovacao.TextMatrix(MSHFlexGridRenovacao.Rows - 1, 7) = Format(IIf(IsNull(!TotalOrcamento), vbNullString, !TotalOrcamento), cMaskCurrency)
                            MSHFlexGridRenovacao.AddItem vbNullString
                            .MoveNext
                           
                     Loop
                     .Close
               Else
                    S_ErroBox "Contrato não encontrado.", _
                               "Verifique o numero do contrato digitado.", _
                               "Consistencia de Dados..."
                    txtContratoRenovar.SetFocus
               End If
          End With
          
erroContratosLancados:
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
             End If
        End With
        rstFaixaAcessorio.Close
        
        FReturnValorFaixaAcessorio = 0
End Function


Private Sub ScomboObra()
                  
                  Dim rstObra As New ADODB.Recordset
                  Dim cmdObra As New ADODB.Command
                  comboObra.Clear
                  
                  Set cmdObra.ActiveConnection = CnnConexao
                      cmdObra.CommandText = "SP_ReturnObrasCliente"
                  Set rstObra = cmdObra.Execute(, comboCliente.id, adCmdStoredProc)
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
                          comboCliente.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstClienteNovo = Nothing
                       Set cmdClienteNovo = Nothing
                  End With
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
                          comboCliente.DataArray = .GetRows(.RecordCount)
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
                    Set cmdCombo = Nothing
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
End Sub

Private Sub actDataInicioRenovacao_GotFocus()
         With actDataInicioRenovacao
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataInicioRenovacao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtDiasRenovacao.SetFocus
End Sub

Private Sub actDataInicioRenovacao_LostFocus()
        actDataInicioRenovacao.BackColor = IniColorLostFocus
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
                TxtNomeObra.Text = IIf(IsNull(comboCliente.Text), vbNullString, comboCliente.Text)
                txtEnderecoObra.Text = IIf(IsNull(txtEndereço.Text), vbNullString, txtEndereço.Text)
                txtNroObra.Text = IIf(IsNull(txtNroCliente.Text), vbNullString, txtNroCliente.Text)
                txtBairroObra.Text = IIf(IsNull(txtBairro.Text), vbNullString, txtBairro.Text)
                txtCidadeObra.Text = IIf(IsNull(txtCidade.Text), vbNullString, txtCidade.Text)
                txtEstadoObra.Text = IIf(IsNull(txtEstado.Text), vbNullString, txtEstado.Text)
                txtComplementoObra.Text = IIf(IsNull(comboCliente.Column(9)), vbNullString, comboCliente.Column(9))
                txtNroObra.Text = IIf(IsNull(comboCliente.Column(10)), vbNullString, comboCliente.Column(10))
                If Not IsNull(comboCliente.Column(8)) Then
                    MasCepObra.Text = IIf(IsNull(comboCliente.Column(8)), vbNullString, Left(comboCliente.Column(8), 5) & "-" & Right(comboCliente.Column(8), 3))
                    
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
                    If comboCliente.id > 0 Then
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
        Dim CountForButton As Integer
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        Dim rstControleSerieFaturas As New ADODB.Recordset
        Let sqlUltimaFatura = "Select * From Vendas_ConfiguracaoFaturamento " & _
                              "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
                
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
               Case 26: GerarBoletos
               Case 25: FrameCadastroClientes.Visible = False: SCadastroCliente
               Case 24: FrameCadastroClientes.Visible = False: comboCliente.SetFocus
               Case 23: FrameCadastroObras.Visible = False: SCadastroObra
               Case 22: FrameCadastroObras.Visible = False: comboObra.SetFocus
               Case 21: SRenovacaoContrato
               Case 20: FrameRenovacao.Visible = False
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
                    txtMotivoEncerramento.SetFocus
               Case 16: STermoEntrega False
               Case 15: STermoEntrega True
               Case 14
                        Set rstControleSerieFaturas = CreateObject("ADODB.RecordSet")
                        Set rstControleSerieFaturas.ActiveConnection = CnnConexao
                            rstControleSerieFaturas.Open sqlUltimaFatura, , adOpenKeyset, adCmdTable
                        With rstControleSerieFaturas
                             axDescricaoUnicaFatura = !FlagDescricaoUnicaFatura
                        End With
                        SConsultarFatura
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
                   
                     Set rstControleSerieFaturas = CreateObject("ADODB.RecordSet")
                     Set rstControleSerieFaturas.ActiveConnection = CnnConexao
                         rstControleSerieFaturas.Open sqlUltimaFatura, , adOpenKeyset, adCmdTable
                     With rstControleSerieFaturas
                          If !FlagControleSerieFaturas Then
                                FrameGerarDuplicata.Visible = True:
                                mcroundbuttonMenu(31).Enabled = True: mcroundbuttonMenu(32).Enabled = True
                                FrameGerarDuplicata.Top = 0
                                axDescricaoUnicaFatura = !FlagDescricaoUnicaFatura
                                If !FlagDescricaoUnicaFatura Then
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
                     End With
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
               Case 10
                     '  If vrtSituacao.Text = "ENCERRADO" Or vrtSituacao.Text = "CANCELADO" Then
                     '      S_ErroBox "Contrato já Encerrado ou Cancelado. Não pode ser Encerrado gerar Renovação. ", _
                     '                "Verifique o Status do Contrato.", _
                     '                "Validação de Campo..."
                     '       Exit Sub
                     '  End If

                       FrameRenovacao.Visible = True: FrameRenovacao.Top = 50
                       txtContratoRenovar.Text = txtContrato.Text
                       txtClienteRenovacao.Text = comboCliente.Text
                       txtObraRenovacao.Text = comboObra.Text
                       SGradeRenovacaoContratos
                       SContratosLancados txtContratoRenovar.Text
                       
                       If MSHFlexGridRenovacao.Rows > 2 Then actDataInicioRenovacao.SetFocus
                       
                       'txtContratoRenovar.SetFocus
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave False
               Case 6
                       If vrtSituacao.Text = "CANCELADO" Then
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
          Dim Cmd As New ADODB.Command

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
                                               rstAcessorios.MoveLast
                                               rstAcessorios.MoveFirst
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
            'SCorPelaRequisicaoAcessorio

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
      
          Dim Axcont As Integer
          Dim CelulaAnterior As Integer
          Dim EquipaAnt As String
          Dim EquipamentoLancado As Boolean
          Dim QuantidadeXValor As Currency
          Dim Cmd As New ADODB.Command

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
             .Col = 1: .Text = "Nro Orç.": .ColWidth(1) = 800: .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .Text = "Data": .ColWidth(2) = 1150: .ColAlignment(2) = flexAlignCenterCenter
        End With

End Sub

Private Sub SGradeRenovacaoContratos()
        With MSHFlexGridRenovacao
             .Clear: .Rows = 2: .Cols = 8: .Row = 0
             .Col = 0: .ColWidth(0) = 0
             .Col = 1: .Text = "Contrato": .ColWidth(1) = 1500: .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .Text = "Data Inicio": .ColWidth(2) = 1500: .ColAlignment(2) = flexAlignCenterCenter
             .Col = 3: .Text = "Dias": .ColWidth(3) = 1300: .ColAlignment(3) = flexAlignCenterCenter
             .Col = 4: .Text = "Data Fim": .ColWidth(4) = 1500: .ColAlignment(4) = flexAlignCenterCenter
             .Col = 5: .Text = "Fatura": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignCenterCenter
             .Col = 6: .Text = "Data Fatura": .ColWidth(6) = 1500: .ColAlignment(6) = flexAlignCenterCenter
             .Col = 7: .Text = "Valor": .ColWidth(7) = 1500: .ColAlignment(7) = flexAlignRightCenter
             .Row = 1: .Col = 2
         End With
        S_EndOFMessage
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
                      If comboCliente.id = 0 Then
                         S_ErroBox "O Cliente não foi informado.", _
                                   "É necessário informar um cliente para o Pedido.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                      If Left(EmpresaNome, 7) <> "CASSIUS" Then
                            If IDCliente <> 0 And IDCliente <> comboCliente.id Then
                                  comboCliente.id = IDCliente
                                  S_ErroBox "O Cliente não pode ser alterado.", _
                                            "Depois de gravado o Pedido, o cliente não pode ser alterado.", _
                                            "Validação de Campos"
                                  Let Flag = False
                            End If
                       End If
                       If comboCliente.Column(8) = "" Or comboCliente.Column(8) = "_____-___" And EmpresaNome = "A. G Locação de Maquinas e Equipamentos Eireli. EPP" Then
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
                 Case "ClienteRenovacao"
                     If txtClienteRenovacao.Text = vbNullString Then
                         S_ErroBox "O Cliente de Renovação não foi informado.", _
                                   "É necessário informar um cliente para a Renovação.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                 Case "ObraRenovacao"
                      If txtObraRenovacao.Text = vbNullString Then
                        S_ErroBox "A Obra de Renovação não foi informada...", _
                                  "É necessário informar uma Obra para a Renovação.", _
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
                                         If comboCliente.id <> !ID_Cliente Then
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
                    Case "Cliente": comboCliente.SetFocus
                    Case "CepCadastroCliente": FrameCadastroClientes.Visible = True: FrameCadastroClientes.Top = 120: MaskCepCliente.SetFocus
                    Case "Obra": comboObra.SetFocus
                    Case "Contrato": comboCliente.SetFocus
                    Case "ClienteRenovacao": txtClienteRenovacao.SetFocus
                    Case "VencimentoLocacao": txtDiasContrato.SetFocus
            End Select
          End If

          FOrcamento = Flag
          S_EndOFMessage
End Function

Private Sub SToCancelaFatura()

        On Error GoTo errGoSToExcludeCancelaFatura
        Dim SituacaoAnterior As String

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
                                                       "Where Documento = '" & txtFatura.Text & "'"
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
             Exit Sub

errGoSToExcludeCancelaFatura:
   Select Case F_Err(Err.Number, "SToExclude", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage

End Sub
Private Sub SToCancelaPedido()
        
        On Error GoTo errGoSToExclude
        Dim SituacaoAnterior As String

        If Trim(vrtIDOrcamento.Text) = vbNullString Then
           S_ErroBox "Não existe Pedido carregado no momento.", _
                     "Carregue o Pedido que deseja Cancelar.", _
                     "Cancelar cancelada..."
           GoTo GoSToExclude
        End If
        If vrtSituacao.Text = "CANCELADO" Then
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
                            End If
                            
                            MsgBox "Cancelamento concluido com sucesso.", vbExclamation, "Cancelamento!"
                                  
                            FrameCancelamento.Visible = False
                                  
                            txtAutomatico.Text = LabelCodigo.Caption
                         End If
                    End With

GoSToExclude:
             S_EndOFMessage
             Exit Sub

errGoSToExclude:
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

          S_Message "Procura o  Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(WhatReport)
                    
                    Set pCrystalSubReport = pCrystalReport.OpenSubreport("SubEquipamentos")
                    For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next
                        
                    Set pCrystalSubReport = pCrystalReport.OpenSubreport("SubReportAcessorios.rpt")
                    For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next

                    S_ImpPreview

          S_Message "Carregando View do Relatório..."
                    pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                            " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text
                                                          '  " and {Vendas_OrcamentosAcessorios.ID_Orcamento} = " & vrtIDOrcamento.Text
                                                          '  " and {Vendas_OrcamentosEquipamento.ID_Orcamento} = " & vrtIDOrcamento.Text
                    pCrystalReport.FormulaFields.GetItemByName("ParameterMarketing").Text = "'" & IniReportParameterMarketing & "'"
                    pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & IniReportParameterObservation & "'"
                    pCrystalReport.FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", "'False'")
                    
          S_Message "Localizando base de dados para relatório..."
                    For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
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
         On Error GoTo errGoSToLoad

         SToNew

         With rstOrcamento
                If .RecordCount = 0 Then GoTo GoSToLoad

                S_Message "Cabeça do Orcamento..."
                        mcroundbuttonMenu(26).Visible = False
                        IDObra = !ID_Obra
                        IDCliente = !ID_Cliente
                        LabelCodigo.Caption = F_Zero(CStr(!ID_Orcamento), 5)
                        vrtSituacao.Text = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                        vrtIDOrcamento.Text = !ID_Orcamento
                        IDOrcamento = !ID_Orcamento
                        IDFaturaUnificada = IIf(IsNull(!ID_FaturaUnificada), 0, !ID_FaturaUnificada)
                        comboCliente.id = IIf(IsNull(!ID_Cliente), 0, !ID_Cliente)
                        ComboVendedor.id = IIf(IsNull(!ID_Vendedor), 0, !ID_Vendedor)
                        
                        txtEndereço.Text = IIf(IsNull(comboCliente.Column(3)), vbNullString, comboCliente.Column(3))
                        txtBairro.Text = IIf(IsNull(comboCliente.Column(4)), vbNullString, comboCliente.Column(4))
                        txtCidade.Text = IIf(IsNull(comboCliente.Column(5)), vbNullString, comboCliente.Column(5))
                        txtEstado.Text = IIf(IsNull(comboCliente.Column(6)), vbNullString, comboCliente.Column(6))
                        comboObra.id = IIf(IsNull(!ID_Obra), 0, !ID_Obra)
                        txtDataFatura.Text = IIf(IsNull(!DataFatura), vbNullString, !DataFatura)
                        txtFatura.Text = IIf(IsNull(!NumeroFatura), vbNullString, !NumeroFatura)
                        txtNotaFiscal.Text = IIf(IsNull(!NotaFiscal), vbNullString, !NotaFiscal)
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
                        If Not IsNull(!FlagDescricaoUnicaFatura) Then axDescricaoUnicaFatura = !FlagDescricaoUnicaFatura
                        If Not IsNull(!DescricaoUnicaFatura) Then txtDescricaoFatura.Text = !DescricaoUnicaFatura
                        If Not IsNull(!FlagTipoFatura) Then TipoGerarFatura = !FlagTipoFatura
                         
                        If txtNotaFiscal.Text = "0" Then txtNotaFiscal.Text = vbNullString
                        If txtFatura.Text = "0" Then txtFatura.Text = vbNullString
                        If !FlagFaturaUnificada Then
                           FrameFatura.Caption = "Fatura Unificada"
                        Else
                           FrameFatura.Caption = "Fatura"
                        End If
                        
                        If Len(Trim(txtFatura.Text)) > 0 Then mcroundbuttonMenu(26).Visible = False ' True
                        If Not IsNull(!DataEncerramento) Then
                              LblEncerrado.Visible = True
                              LblDataEncerrado.Visible = True
                              LblEncerradoPor.Visible = True
                              LblDataEncerrado.Caption = !DataEncerramento
                              LblEncerradoPor.Caption = IIf(IsNull(!EncerradoPor), "", !EncerradoPor)
                              mcroundbuttonMenu(26).Visible = False
                        Else
                              LblEncerrado.Visible = False
                              LblDataEncerrado.Visible = False
                              LblDataEncerrado.Caption = vbNullString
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
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 3) = IIf(IsNull(!Patrimonio), vbNullString, !Patrimonio)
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
                            MSHFlexGridOrcamento.AddItem vbNullString
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridOrcamento
         SCorPelaRequisicaoItens
         Rem *******************************************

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
                                MSHFlexGridAcessorios.AddItem vbNullString
                           End If
                          .MoveNext
                 Loop
              End If
              .Close
              Set rstAcessorios = Nothing
              Set CmdAcessorios = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridAcessorios
         SCorPelaRequisicaoAcessorio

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
                'Do While Not .EOF
                         MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 0) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                         MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                         If Not IsNull(!DataVencimento) Then MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 2) = IIf(IsNull(!DataVencimento), vbNullString, F_Week(!DataVencimento, IniToShowExtenseDate))
                         MSHFlexGridPagamento.AddItem vbNullString
                
                         '.MoveNext
                'Loop
             Else
                   MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 0) = Format(IIf(IsNull(rstOrcamento!TotalOrcamento), 0, rstOrcamento!TotalOrcamento), cMaskCurrency)
                   MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 1) = IIf(IsNull(rstOrcamento!VencimentoFatura), vbNullString, rstOrcamento!VencimentoFatura)
                   If Not IsNull(rstOrcamento!VencimentoFatura) Then MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 2) = IIf(IsNull(rstOrcamento!VencimentoFatura), vbNullString, F_Week(rstOrcamento!VencimentoFatura, IniToShowExtenseDate))
                        
             End If
             .Close
             Set rstAcessorios = Nothing
             Set CmdAcessorios = Nothing
        End With
        
        'Verifica no Financeiro se a Fatura foi paga
         Set cmdFaturas.ActiveConnection = CnnConexao
             cmdFaturas.CommandText = "SP_ReturnStatusFinanceiro"
         Set rstFaturas = cmdFaturas.Execute(, vrtIDOrcamento.Text, adCmdStoredProc)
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
        comboCliente.SetFocus

GoSToLoad:
         S_EndOFMessage
         Exit Sub

errGoSToLoad:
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
        Dim xContaDetalhe As Integer
        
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
'                 If txtFatura.Text <> "" And LabelTotalOrcamento.Caption <> ValorAtual Then
'                       MsgBox "Contrato Faturado não pode ter seu valor alterado. Se precisar cancelar a Fatura e gere uma nova.", vbExclamation + vbOKOnly, "Consistencia de Dados"
'                       Exit Sub
'
'                 End If
                 StoAbrirTabelasAuxiliares
                 
                 SCalculoTotalNaGrade
                 
                 DataExpirar = DateAdd("d", 5, DataDemo)
                 
                 If Format(DataExpirar, "yyyy/mm/dd") < Format(actDataInicioContrato.Text, "yyyy/mm/dd") Then
                          MsgBox "Erro ao abrir arquivo de Pedidos. Chame o suporte tecnico.", vbExclamation + vbOKOnly, "Consistencia de Dados"
                          Exit Sub
                 End If

        S_Message "Gravando"
                  With rstOrcamento
                       If Trim(vrtIDOrcamento.Text) = vbNullString Then
                          .AddNew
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
                           !ID_Cliente = comboCliente.id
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
                           !DataFatura = IIf(Trim(txtDataFatura.Text) = vbNullString, Null, txtDataFatura.Text)
                           !FlagDescricaoUnicaFatura = axDescricaoUnicaFatura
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
                                                         rstOrcamentoEquipamento!Patrimonio = IIf(Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString, Null, .TextMatrix(CountDetalhes, 3))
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
                                                                           CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = " & comboCliente.id & ", " & _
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
                                                                                         End If
                                                                           End If
                                                                     End If
                                                                 End If
                                                       End If
                                         
                                         Else
                                         
                                                If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                                     rstOrcamentoEquipamento.AddNew
                                                     rstOrcamentoEquipamento!ID_Empresa = EmpresaID
                                                     rstOrcamentoEquipamento!ID_Orcamento = IDOrcamento
                                                     rstOrcamentoEquipamento!ID_Equipamento = .TextMatrix(CountDetalhes, 0)
                                                     rstOrcamentoEquipamento!Codigo = .TextMatrix(CountDetalhes, 1)
                                                     rstOrcamentoEquipamento!Descricao = IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2))
                                                     rstOrcamentoEquipamento!Patrimonio = IIf(Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString, Null, .TextMatrix(CountDetalhes, 3))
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
                                                               CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = " & comboCliente.id & ", " & _
                                                                                  " ID_Obra = " & comboObra.id & ", " & _
                                                                                  " ID_Pedido = " & vrtIDOrcamento.Text & ", " & _
                                                                                  " Contrato = '" & AxContrato & "' " & _
                                                                                  " Where ID_Produto = " & .TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & .TextMatrix(CountDetalhes, 3) & "'"
                                                       End If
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
                                           If Trim(.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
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
                                   Let IncluirFatura = "Insert Into Vendas_OrcamentosFaturas (ID_Empresa, ID_Orcamento, DataVencimento, Valor, DataCadastro) " & _
                                                     "Values " & _
                                                     "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) & "', " & Replace(Replace(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0), ".", ""), ",", ".") & ",'" & Date & "')"
                                   CnnConexao.Execute (IncluirFatura)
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

errGoSToSave:
         CnnConexao.RollbackTrans
         MsgBox "Ocorreu um erro ao gerar o Pedido. Verifique os dados digitados!", vbExclamation + vbOKOnly, "Consistência de Dados"
   
         rstOrcamento.Close
    
         Set rstOrcamento = CreateObject("ADODB.RecordSet")
         Set rstOrcamento.ActiveConnection = CnnConexao
             rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
         S_EndOFMessage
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
                           
                           Rem *** GRAVANDO CABEÇA DO ORÇAMENTO ***
                           !ID_Empresa = EmpresaID
                           !ID_Cliente = comboCliente.id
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
                           !DataFatura = IIf(Trim(txtDataFatura.Text) = vbNullString, Null, txtDataFatura.Text)
                           !FlagDescricaoUnicaFatura = axDescricaoUnicaFatura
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
        mcroundbuttonMenu(26).Visible = False
        LblEquipamentosDevolvidos.Visible = False
        lblCorDevolvida.Visible = False
        mcroundbuttonMenu(13).Enabled = True
        FlagClienteBloqueado = False

        SGradeTitulo
        SGradeCondicoesPagamento

        comboCliente.SetFocus
        S_EndOFMessage
        Exit Sub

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
                        'If IDOrcamento = 0 Then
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
          Dim Cmd As New ADODB.Command

          With MSHFlexGridOrcamento
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 1 'Código
                                        If Trim(.Text) = vbNullString Then
                                           With MSHFlexGridAcessorios
                                                .Col = 1: .SetFocus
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
                                                     If Not IsNull(rstCarregaPatrimonio!Patrimonio) Then .TextMatrix(.Row, 3) = rstCarregaPatrimonio!Patrimonio
                                       Else
                                       
                                                    If rstCarregaPatrimonio.RecordCount = 1 Then
                                                         If Not IsNull(rstCarregaPatrimonio!Patrimonio) Then .TextMatrix(.Row, 3) = rstCarregaPatrimonio!Patrimonio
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
                                           
                                           If MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 0) <> "" Then
                                                    Set cmdPatrimonio.ActiveConnection = CnnConexao
                                                        cmdPatrimonio.CommandText = "SPVendas_ReturnPatrimonioPedido"
                                                    'Set rstPatrimonio = cmdPatrimonio.Execute(, Array(209, "0400"), adCmdStoredProc)
                                                     Set rstPatrimonio = cmdPatrimonio.Execute(, Array(.TextMatrix(.Row, 0), .TextMatrix(.Row, .Col)), adCmdStoredProc)
                                                    
                                                    If rstPatrimonio.RecordCount > 0 Then
                                                        If rstPatrimonio!ID_Cliente > 0 And Not axControlarEstoque Then
                                                            S_ErroBox "O equipamento com este Patrimonio está locado no cliente " & rstPatrimonio!Cliente, _
                                                                      "Equipamento está locado.", _
                                                                      "Validação de Campo..."
                                                           .Col = 3: .SetFocus
                                                           Exit Sub
                                                        End If
                                                    Else
                                                        S_ErroBox "Patrimonio não foi localizado", _
                                                                 "Verifique se houve o cadastro deste Patrimonio para este equipamento.", _
                                                                 "Validação de Campo..."
                                                       .Col = 3:  .SetFocus
                                                       S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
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
                                                           Exit Sub
                                                        End If
                                                    
                                                    Else
                                                        
                                                        S_ErroBox "Patrimonio não foi localizado", _
                                                                 "Verifique se houve o cadastro deste Patrimonio para este equipamento.", _
                                                                 "Validação de Campo..."
                                                       .Col = 3:  .SetFocus
                                                       S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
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
                                    Case 4 'Unidade
                                          .Col = 5
                                    Case 5 'Vr Venda
                                           If Trim(.Text) = vbNullString Then .Text = 1
                                           'CARREGA OS ACESSORIOS DO EQUIPAMENTO
                                           
                                           '.TextMatrix(.Row, 9) = Format((IIf(Trim(.TextMatrix(.Row, 6)) = vbNullString, 0, .TextMatrix(.Row, 6)) _
                                           '                      * IIf(Trim(.TextMatrix(.Row, 7)) = vbNullString, 0, .TextMatrix(.Row, 7))) _
                                           '                      - IIf(Trim(.TextMatrix(.Row, 8)) = vbNullString, 0, .TextMatrix(.Row, 8)), cMaskCurrency)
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
                                              .TextMatrix(.Row, 7) = Format(FReturnValorFaixa(.TextMatrix(.Row, 0), IIf(Len(Trim(txtDiasContrato.Text)) = 0, 0, txtDiasContrato.Text)), cMaskCurrency)
                                              '.TextMatrix(.Row, 9) = Format((IIf(Trim(.TextMatrix(.Row, 6)) = vbNullString, 0, .TextMatrix(.Row, 6)) _
                                              '                   * IIf(Trim(.TextMatrix(.Row, 5)) = vbNullString, 0, .TextMatrix(.Row, 5))) _
                                              '                   - IIf(Trim(.TextMatrix(.Row, 8)) = vbNullString, 0, .TextMatrix(.Row, 8)), cMaskCurrency)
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
                                              '.TextMatrix(.Row, 9) = Format((IIf(Trim(.TextMatrix(.Row, 6)) = vbNullString, 0, .TextMatrix(.Row, 6)) _
                                              '                      * IIf(Trim(.TextMatrix(.Row, 7)) = vbNullString, 0, .TextMatrix(.Row, 7))) _
                                              '                      - IIf(Trim(.TextMatrix(.Row, 8)) = vbNullString, 0, .TextMatrix(.Row, 8)), cMaskCurrency)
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
                                           'S_FlexColor RGB(193, 223, 239), RGB(225, 225, 255), MSHFlexGridOrcamento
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
            'SCorPelaRequisicaoItens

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

Private Sub txtContratoRenovar_GotFocus()
          With txtContratoRenovar
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtContratoRenovar_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             If Len(Trim(txtContratoRenovar.Text)) > 0 Then
                txtContratoRenovar.Text = F_Zero(txtContratoRenovar.Text, 5)
                SContratosLancados txtContratoRenovar.Text
                 If MSHFlexGridRenovacao.Rows > 2 Then actDataInicioRenovacao.SetFocus
             End If
          End If
End Sub

Private Sub txtContratoRenovar_LostFocus()
        txtContratoRenovar.BackColor = IniColorLostFocus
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


Private Sub txtDiasRenovacao_GotFocus()
         With txtDiasRenovacao
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtDiasRenovacao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
             If Len(Trim(txtDiasRenovacao.Text)) > 0 And Len(Trim(actDataInicioRenovacao.Text)) > 0 Then
                   If FlagPrazoLocacaoInclusive Then
                         txtVencimentoRenovacao.Text = DateAdd("d", Val(txtDiasRenovacao.Text) - 1, actDataInicioRenovacao.Text)
                   Else
                         txtVencimentoRenovacao.Text = DateAdd("d", Val(txtDiasRenovacao.Text), actDataInicioRenovacao.Text)
                   End If
                   mcroundbuttonMenu(21).SetFocus
             End If
         End If
End Sub

Private Sub txtDiasRenovacao_LostFocus()
        txtDiasRenovacao.BackColor = IniColorLostFocus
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
           txtEndereço.Text = IIf(IsNull(comboCliente.Column(3)), vbNullString, comboCliente.Column(3))
           txtNumero.Text = IIf(IsNull(comboCliente.Column(10)), vbNullString, comboCliente.Column(10))
           txtBairro.Text = IIf(IsNull(comboCliente.Column(4)), vbNullString, comboCliente.Column(4))
           txtCidade.Text = IIf(IsNull(comboCliente.Column(5)), vbNullString, comboCliente.Column(5))
           txtEstado.Text = IIf(IsNull(comboCliente.Column(6)), vbNullString, comboCliente.Column(6))
           txtCondicoesPagamento.Text = IIf(IsNull(comboCliente.Column(7)), vbNullString, comboCliente.Column(7))
           
           'Verifica se Cliente está bloqueado
           SVerificaClienteBloqueado
           
           ScomboObra
        End If
End Sub

Private Sub comboObra_GotFocus()
        S_LockButton Me, True
        WhereIm = False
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
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_Orcamentos") Then GoTo GoF_ResearchTables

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
                  SConfiguracaoFaturamento
                  If Left(EmpresaNome, 5) = "CILAN" Or EmpresaNome = "ENERGHISAN LOCAÇÕES LTDA" Then
                     txtContrato.Enabled = True
                     txtSubContrato.Enabled = True
                  End If
                  comboCliente.SetFocus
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
         On Error GoTo errGerarContrato
        
        If txtContrato.Text = "" Then
            S_ErroBox "Para gerar Contrato, primeiro Grave o pedido.", _
                      "Contrato não informado.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        If vrtIDOrcamento.Text = "" Then
            S_ErroBox "Para gerar o Contrato, o Pedido precisa ser gravado antes", _
                      "Pedido não gravado.", _
                      "Validação de Campo..."
            Exit Sub
       End If
       If CDbl(LabelTotalOrcamento.Caption) = 0 Then
           S_ErroBox "O Contrato não pode ser gerado com valor Zero. Informe os Equipamentos para o Pedido", _
                      "Incluir os equipamentos locados.", _
                      "Validação de Campo..."
            Exit Sub
       End If
       
       S_Message "Preparando dados para gerar o Contrato..."
        PosicionaMouse
        MSGAlerta.titulo = "CONTRATO"
        MSGAlerta.Mensagem = "Gerando dados para contrato. Aguarde..."
        MSGAlerta.Show
        DoEvents
        
        SToAtualizaValores
       'Carrega os Equipamentos e Acessorios em TempRelatorio
       EquipamentosTempRelatorio
       
       S_RegistraLogErros 0, "Time de 3 Segundos", "SGerarContrato"
       Sleep 3000
       Unload MSGAlerta
       
       S_RegistraLogErros 0, "Pesquisa em Orçamentos", "SGerarContrato"
       
       If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
       rstOrcamento.Find "ID_Orcamento = " & vrtIDOrcamento.Text
       If Not rstOrcamento.EOF Then
                        Dim CountTable As Long

                        S_RegistraLogErros 0, "Carregando View do Relatório...", "SGerarContrato"
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(FlagPatrimonio, "rptContrato.rpt", "rptContratoSemPatrimonio.rpt"))

                        S_RegistraLogErros 0, "Carregando DataBase...", "SGerarContrato"
                        Set pCrystalDatabase = pCrystalReport.DataBase
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_RegistraLogErros 0, "S_ImpPreview...", "SGerarContrato"
                        S_ImpPreview

                        S_RegistraLogErros 0, "Verificando localização da base de dados...", "SGerarContrato"
                        For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                            
                        Next
                       ' If EmpresaCNPJ <> "02.776.135/0001-79" And EmpresaCNPJ <> "01.899.261/0001-58" And EmpresaCNPJ <> "11.238.694/0001-16" Then
                        If FlagContratoComSubRelatorio Then
                           'If EmpresaCNPJ <> "02.776.135/0001-79" And EmpresaCNPJ <> "01.899.261/0001-58" And EmpresaCNPJ <> "11.238.694/0001-16" And EmpresaCNPJ <> "16.966.119/0001-53" And EmpresaCNPJ <> "13.859.975/0001-11" Then
                                Set pCrystalSubReport = pCrystalReport.OpenSubreport("Equipamentos")
                                For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                                    pCrystalDatabaseTable.Location = IniPathDataBase
                                Next
                                
                                Set pCrystalSubReport = pCrystalReport.OpenSubreport("Contrato_Acessorios")
                                For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                                    pCrystalDatabaseTable.Location = IniPathDataBase
                                Next
                           'End If
                        End If
                       S_RegistraLogErros 0, "RecordSelectionFormula", "SGerarContrato"
                        pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                                " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text
                                                                
                        S_RegistraLogErros 0, "CRViewerRelatorios", "SGerarContrato"
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        
                        S_RegistraLogErros 0, "ToolsIimpression.CRViewerRelatorios.ViewReport", "SGerarContrato"
                        ToolsIimpression.CRViewerRelatorios.ViewReport
      Else
                        S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      
      S_EndOFMessage
      Exit Sub
      
errGerarContrato:
         S_ErroBox "Erro ao gerar o Contrato, verifique as informações. Salve o Pedido novamente e clique para gerar o Contrato", _
                   "Gravar Pedido novamente e Gerar Contrato.", _
                   "Validação de Campo..."
      
End Sub
Private Sub STermoEntrega(TermoEntrega As Boolean)
On Error Resume Next

         If vrtIDOrcamento.Text = "" Then
            S_ErroBox "Para gerar o Termo de Entrega, o Pedido precisa ser gravado antes", _
                      "Pedido não gravado.", _
                      "Validação de Campo..."
            Exit Sub
         End If
       
        
        'carregar os equipamentos e acessorios num só arquivo
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstTempEquipamentos As New ADODB.Recordset
         Dim cmdTempEquipamentos As New ADODB.Command
         Dim quantidade As Double
         
         Set cmdTempEquipamentos.ActiveConnection = CnnConexao
             cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstTempEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            If !Codigo <> vbNullString Then
                                     If !QuantidadeDevolvida > 0 Then
                                         quantidade = !quantidade - !QuantidadeDevolvida
                                     Else
                                       quantidade = !quantidade
                                     End If
                                    If quantidade > 0 Then
                                           CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Patrimonio, Unidade, Quantidade, Unitario, Total) " & _
                                                              "Values " & _
                                                              "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Patrimonio & "', '" & !UnidadeMedida & "', " & Replace(quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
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
         Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(IDOrcamento, EmpresaID), adCmdStoredProc)
         With rstTempAcessorios
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Do While Not .EOF
                         If !Codigo <> vbNullString Then
                                If !QuantidadeDevolvida > 0 Then
                                      quantidade = !quantidade - !QuantidadeDevolvida
                                Else
                                       quantidade = !quantidade
                                End If
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                       "Values " & _
                                                       "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Unidade & "', " & Replace(quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                          End If
                          .MoveNext
                 Loop
              End If
              .Requery
              .Close
              Set rstTempAcessorios = Nothing
              Set cmdTempAcessorios = Nothing
         End With
         
        Sleep 3000
        
       If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
       rstOrcamento.Find "ID_Orcamento = " & vrtIDOrcamento.Text
       If Not rstOrcamento.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(TermoEntrega, "rptTermoEntrega.rpt", "rptTermoRetira.rpt"))

                        Set pCrystalDatabase = pCrystalReport.DataBase
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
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
      S_EndOFMessage

End Sub

Private Sub GerarComprovante()

        If Len(Trim(LblDataEncerrado.Caption)) = 0 Then
            S_ErroBox "Para gerar Comprovante de Encerramento encerrar primeiro o contrato", _
                      "Este Contrato não foi encerrado.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        'carregar os equipamentos e acessorios num só arquivo
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstTempEquipamentos As New ADODB.Recordset
         Dim cmdTempEquipamentos As New ADODB.Command
         Dim quantidade As Double
         
         Set cmdTempEquipamentos.ActiveConnection = CnnConexao
             cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstTempEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                              If !QuantidadeDevolvida > 0 Then
                                  quantidade = !quantidade - !QuantidadeDevolvida
                              Else
                                quantidade = !quantidade
                              End If
                             If quantidade > 0 Then
                                    CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Patrimonio, Unidade, Quantidade, Unitario, Total) " & _
                                                       "Values " & _
                                                       "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Patrimonio & "', '" & !UnidadeMedida & "', " & Replace(quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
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
         Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(IDOrcamento, EmpresaID), adCmdStoredProc)
         With rstTempAcessorios
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Do While Not .EOF
                         If !quantidade <> vbNullString Then
                                If !QuantidadeDevolvida > 0 Then
                                      quantidade = !quantidade - !QuantidadeDevolvida
                                Else
                                       quantidade = !quantidade
                                End If
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                       "Values " & _
                                                       "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Unidade & "', " & Replace(quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                          End If
                          .MoveNext
                 Loop
              End If
              .Requery
              .Close
              Set rstTempAcessorios = Nothing
              Set cmdTempAcessorios = Nothing
         End With
         
        Sleep 3000
        
       If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
       rstOrcamento.Find "ID_Orcamento = " & vrtIDOrcamento.Text
       If Not rstOrcamento.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptComprovanteEncerramento.rpt")

                        Set pCrystalDatabase = pCrystalReport.DataBase
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                                " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text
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

Private Sub SConsultarFatura()

        On Error GoTo ErrorConsultaFatura

        Dim CountGrid As Integer
        Dim CountTable As Long
       
        If Len(Trim(txtFatura.Text)) = 0 Then
            S_ErroBox "Não foi gerado fatura para este contrato. Gere a Fatura para depois consulta-la.", _
                      "Fatura Não Gerada.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        
        If rstOrcamento!FlagFaturaUnificada Then
                    Dim rstFaturaDescricaoUnica As New ADODB.Recordset
                    Dim cmdFaturaDescricaoUnica As New ADODB.Command
                        
                    Let sqlUltimaFatura = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                           "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
                     
                     Set rstFaturaDescricaoUnica = CreateObject("ADODB.RecordSet")
                     Set rstFaturaDescricaoUnica.ActiveConnection = CnnConexao
                         rstFaturaDescricaoUnica.Open sqlUltimaFatura, , adOpenKeyset, adCmdTable
                     With rstFaturaDescricaoUnica
                              If .RecordCount > 0 Then
                                 .MoveLast: .MoveFirst
                                 If !FlagDescricaoUnicaFatura Then
                                     FlagDescricaoUnica = True
                                 Else
                                     FlagDescricaoUnica = False
                                 End If
                              End If
                     End With
        
                    Dim sqlFaturasUnificadas As String
                    Dim rstFaturasUnificadas As New ADODB.Recordset

                    Let sqlFaturasUnificadas = "Select * From Vendas_OrcamentosFaturasUnificadas " & _
                                      "Where (((Vendas_OrcamentosFaturasUnificadas.FlagExclusao)=False) and ((Vendas_OrcamentosFaturasUnificadas.ID_Empresa)=" & EmpresaID & ")) " & _
                                      "order by ID_OrcamentoFaturaUnificada"


                    Set rstFaturasUnificadas = CreateObject("ADODB.RecordSet")
                    Set rstFaturasUnificadas.ActiveConnection = CnnConexao
                    rstFaturasUnificadas.Open sqlFaturasUnificadas, , adOpenKeyset, adCmdTable
                   
                     rstFaturasUnificadas.Find "ID_OrcamentoFaturaUnificada = " & rstOrcamento!ID_FaturaUnificada
                     If Not rstOrcamento.EOF Then
            
                                    S_Message "Carregando View do Relatório..."
                                    'Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificada.rpt")
                                     If FlagDescricaoUnica Then
                                          Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificadaDescricaoUnica.rpt")
                                          
                                     Else
                                         Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(rstOrcamento!Situacao = "CANCELADO", "rptFaturaUnificadaCancelada.rpt", "rptFaturaUnificada.rpt"))
                                     End If
                                    Set pCrystalDatabase = pCrystalReport.DataBase
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview
            
                                    S_Message "Verificando localização da base de dados..."
                                    
                                    If Left(EmpresaNome, 7) <> "CASSIUS" Then
                                        Set pCrystalSubReport = pCrystalReport.OpenSubreport("Contratos")
                                        For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                                            pCrystalDatabaseTable.Location = IniPathDataBase
                                        Next
                                    End If
                                    For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next
            
                                    If FlagDescricaoUnica Then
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
        
        
        Else
        
                    'carregar os equipamentos e acessorios num só arquivo
                    
                     CnnConexao.Execute "Delete * from Temp_Relatorio"
                    
                     Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
                     Dim rstTempEquipamentos As New ADODB.Recordset
                     Dim cmdTempEquipamentos As New ADODB.Command
                     
                     Set cmdTempEquipamentos.ActiveConnection = CnnConexao
                         cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
                     Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
                     With rstTempEquipamentos
                            If .RecordCount > 0 Then
                               .MoveLast: .MoveFirst
                               Do While Not .EOF
                                        If !Codigo <> vbNullString Then
                                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "  " & !Patrimonio & "', '" & !UnidadeMedida & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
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
                     Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(IDOrcamento, EmpresaID), adCmdStoredProc)
                     With rstTempAcessorios
                          If .RecordCount > 0 Then
                             .MoveLast: .MoveFirst
                             Do While Not .EOF
                                     If !ID_Acessorio <> vbNullString Then
                                            CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Unidade & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                                     End If
                                     .MoveNext
                             Loop
                          End If
                          .Requery
                          .Close
                          Set rstTempAcessorios = Nothing
                          Set cmdTempAcessorios = Nothing
                     End With
                  
                     S_Message "Ativando Impressão de Fatura..."
                   
                     If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
                     rstOrcamento.Find "ID_Orcamento = " & vrtIDOrcamento.Text
                     If Not rstOrcamento.EOF Then
                                     If axDescricaoUnicaFatura Then
                                        If rstOrcamento!FlagTipoFatura Then
                                           Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaDescricaoUnica.rpt")
                                        Else
                                           Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptReciboFatura.rpt")
                                        End If
                                    Else
                                       If rstOrcamento!FlagTipoFatura Then
                                             Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(rstOrcamento!Situacao = "CANCELADO", "rptFaturaCancelada.rpt", "rptFatura.rpt"))
                                       Else
                                           Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptReciboFatura.rpt")
                                       End If
                                    End If
                                    Set pCrystalDatabase = pCrystalReport.DataBase
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview
            
                                    S_Message "Verificando localização da base de dados..."
                                    For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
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
        
        Dim CountGrid As Integer
        Dim CountTable As Long
        
        Set pCrystalReport = Nothing
        Set pCrystalDatabase = Nothing
        Set pCrystalDatabaseTables = Nothing
        Set pCrystalSubReport = Nothing
       
        If FaturaUnificada Then
                    Dim sqlFaturasUnificadas As String
                    Dim rstFaturasUnificadas As New ADODB.Recordset

                    Let sqlFaturasUnificadas = "Select * From Vendas_OrcamentosFaturasUnificadas " & _
                                      "Where (((Vendas_OrcamentosFaturasUnificadas.FlagExclusao)=False) and ((Vendas_OrcamentosFaturasUnificadas.ID_Empresa)=" & EmpresaID & ")) " & _
                                      "order by ID_OrcamentoFaturaUnificada"


                    Set rstFaturasUnificadas = CreateObject("ADODB.RecordSet")
                    Set rstFaturasUnificadas.ActiveConnection = CnnConexao
                    rstFaturasUnificadas.Open sqlFaturasUnificadas, , adOpenKeyset, adCmdTable
                   
                     rstFaturasUnificadas.Find "ID_OrcamentoFaturaUnificada = " & IDFaturaUnificadaCancelada
                     If Not rstOrcamento.EOF Then
            
                                    S_Message "Carregando View do Relatório..."
                                    Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificadaCancelada.rpt")
            
                                    Set pCrystalDatabase = pCrystalReport.DataBase
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview
            
                                    S_Message "Verificando localização da base de dados..."
                                    For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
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
        
        
        Else
        
                    'carregar os equipamentos e acessorios num só arquivo
                    
                     CnnConexao.Execute "Delete * from Temp_Relatorio"
                    
                     Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
                     Dim rstTempEquipamentos As New ADODB.Recordset
                     Dim cmdTempEquipamentos As New ADODB.Command
                     
                     Set cmdTempEquipamentos.ActiveConnection = CnnConexao
                         cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
                     Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
                     With rstTempEquipamentos
                            If .RecordCount > 0 Then
                               .MoveLast: .MoveFirst
                               Do While Not .EOF
                                        If !Codigo <> vbNullString Then
                                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "  " & !Patrimonio & "', '" & !UnidadeMedida & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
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
                     Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(IDOrcamento, EmpresaID), adCmdStoredProc)
                     With rstTempAcessorios
                          If .RecordCount > 0 Then
                             .MoveLast: .MoveFirst
                             Do While Not .EOF
                                     If !ID_Acessorio <> vbNullString Then
                                            CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Unidade & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                                     End If
                                     .MoveNext
                             Loop
                          End If
                          .Requery
                          .Close
                          Set rstTempAcessorios = Nothing
                          Set cmdTempAcessorios = Nothing
                     End With
                  
                     S_Message "Ativando Impressão de Fatura..."
                   
                     If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
                     rstOrcamento.Find "ID_Orcamento = " & vrtIDOrcamento.Text
                     If Not rstOrcamento.EOF Then
                                    
                            S_Message "Carregando View do Relatório..."
                            Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaCancelada.rpt")
    
                            Set pCrystalDatabase = pCrystalReport.DataBase
                            Set pCrystalDatabaseTables = pCrystalDatabase.Tables
    
                            S_Message "Parametros redefinidos pelo sistema..."
                            S_ImpPreview
    
                            S_Message "Verificando localização da base de dados..."
                            For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                                pCrystalDatabaseTable.Location = IniPathDataBase
                            Next
    
                            pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                                    " and {Vendas_Orcamentos.ID_Orcamento} = " & vrtIDOrcamento.Text

                            pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & FaturaCancelada & "'"
                            pCrystalReport.FormulaFields.GetItemByName("DataFatura").Text = "'" & DataFaturaCancelada & "'"
                            ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                            ToolsIimpression.CRViewerRelatorios.ViewReport

                     Else
                          S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
                     End If
        
        End If
        Set pCrystalReport = Nothing
        Set pCrystalDatabase = Nothing
        Set pCrystalDatabaseTables = Nothing
        Set pCrystalSubReport = Nothing

        S_EndOFMessage

End Sub

Private Sub SGerarFatura(TipoFatura As Integer)
         
        On Error GoTo SErrorGerarFatura
        
        Dim CountGrid As Integer
        TipoGerarFatura = Str(TipoFatura)
        TipoFaturaFinanceiro = Str(TipoFatura)
        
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
        If Len(Trim(txtContrato.Text)) = 0 Then
            S_ErroBox "Para gerar Fatura, o contrato precisa ser informado", _
                      "Contrato não informado.", _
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
        
        If comboCliente.id = 0 Then
            S_ErroBox "Informe o cliente para poder gerar a Fatura.", _
                      "Cliente não informado.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        

        MSGAlerta.titulo = "Gerar Fatura"
        MSGAlerta.Mensagem = "Preparando Dados para Impressão. Aguarde!"
        MSGAlerta.Show
        DoEvents
        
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
             Let sqlUltimaFatura = "Select UltimaFatura, UltimaFaturaSemRecolhimento From Vendas_ConfiguracaoFaturamento " & _
                                   "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
        
             Set rstUltimaFatura = CreateObject("ADODB.RecordSet")
             Set rstUltimaFatura.ActiveConnection = CnnConexao
             rstUltimaFatura.Open sqlUltimaFatura, , adOpenKeyset, adCmdTable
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
                    
                      If MSHFlexGridPagamento.TextMatrix(1, 1) <> vbNullString Then
                            Let IncluirFatura = "Insert Into Vendas_OrcamentosFaturas (ID_Empresa, ID_Orcamento, DataVencimento, Valor, DataCadastro) " & _
                                                     "Values " & _
                                                     "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & MSHFlexGridPagamento.TextMatrix(1, 1) & "', " & Replace(Replace(MSHFlexGridPagamento.TextMatrix(1, 0), ".", ""), ",", ".") & ",'" & Date & "')"
                            CnnConexao.Execute (IncluirFatura)
                            Dim axTipoFatura As Boolean
                            axTipoFatura = IIf(Trim(TipoGerarFatura) = "1", 1, 0)
                            
                            CnnConexao.Execute "Update Vendas_Orcamentos Set " & _
                                               "NumeroFatura = '" & IIf(IsNull(axUltimaFatura), vbNullString, axUltimaFatura) & "', " & _
                                               "DataFatura = '" & Date & "', " & _
                                               "VencimentoFatura = '" & MSHFlexGridPagamento.TextMatrix(1, 1) & "', " & _
                                               "ID_Banco = " & ComboBanco.id & ", " & _
                                               "ID_NaturezaOperação  = " & ComboNaturezaOperacao.id & ", " & _
                                               "ID_SubGrupo  = " & ComboSubGrupo.id & ", " & _
                                               "CondicoesPagamento = '" & IIf(IsNull(txtCondicoesPagamento.Text), vbNullString, txtCondicoesPagamento.Text) & " ', " & _
                                               "FlagTipoFatura = " & axTipoFatura & _
                                               " Where ID_Orcamento = " & vrtIDOrcamento.Text
                     End If

                      Let sqlOrcamento = "Select * From Vendas_Orcamentos " & _
                                         "Where (((Vendas_Orcamentos.FlagExclusao)=False) and ((Vendas_Orcamentos.ID_Empresa)=" & EmpresaID & ")) " & _
                                         "order by ID_Orcamento"
                                         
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
             cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstTempEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                             If !Codigo <> vbNullString Then
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Patrimonio, Unidade, Quantidade, Unitario, Total) " & _
                                                "Values " & _
                                                "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "  " & !Patrimonio & "', '" & !Patrimonio & "', '" & !UnidadeMedida & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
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
         Dim AxUnidade As String
         
         Set cmdTempAcessorios.ActiveConnection = CnnConexao
             cmdTempAcessorios.CommandText = "SPVendas_ReturnPedidosAcessorios"
         Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(IDOrcamento, EmpresaID), adCmdStoredProc)
         With rstTempAcessorios
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Do While Not .EOF
                         If !Codigo <> vbNullString Then
                                If IsNull(!Unidade) Then
                                   AxUnidade = "PC"
                                Else
                                   AxUnidade = !Unidade
                                End If
                                
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                       "Values " & _
                                                       "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & F_ChangerAccent(AxUnidade) & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                         End If
                         .MoveNext
                 Loop
              End If
              .Requery
              .Close
              Set rstTempAcessorios = Nothing
              Set cmdTempAcessorios = Nothing
         End With
      
        'Insere no Financeiro
        SIntegrandoAoFinanceiro
        
        Sleep (1500)
        
        CnnConexao.CommitTrans
        
        S_Message "Ativando Impressão de Fatura..."
       On Error GoTo ErrorReport
       
       If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
       rstOrcamento.Find "ID_Orcamento = " & vrtIDOrcamento.Text
       If Not rstOrcamento.EOF Then
                        Dim CountTable As Long
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing
                        
                        If axDescricaoUnicaFatura Then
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

                        Set pCrystalDatabase = pCrystalReport.DataBase
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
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
      rstOrcamento.Close
      Set rstOrcamento = Nothing
      Set rstOrcamento = CreateObject("ADODB.RecordSet")
      Set rstOrcamento.ActiveConnection = CnnConexao
      rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
               
      mcroundbuttonMenu(26).Visible = False
      mcroundbuttonMenu(13).Enabled = True
      FrameGerarDuplicata.Visible = False
      Unload MSGAlerta
      S_EndOFMessage
      Exit Sub
      
SErrorGerarFatura:
         Unload MSGAlerta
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
        Dim slqString As String
        
        slqString = "Update Vendas_Orcamentos " & _
                    "Set Situacao = 'ENCERRADO', " & _
                    "DataEncerramento = '" & ActDataEncerramentoContrato.Text & "', " & _
                    "EncerradoPor = '" & NomeUsuario & "', " & _
                    "MotivoEncerramento = '" & txtMotivoEncerramento.Text & "' " & _
                    "Where Contrato = '" & txtContrato.Text & "'"
        
        CnnConexao.Execute slqString
         
       'Libera o Patrimonio
       Dim CountDetalhes As Integer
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
     
     
     Dim rstConfiguracaoNota As New ADODB.Recordset
     Dim sqlConfiguracaoNota As String
     Dim AxEmitirNFe As Boolean
     
     Let sqlConfiguracaoNota = "Select * From Vendas_ConfiguracaoFaturamento " & _
                          "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"

    Set rstConfiguracaoNota = CreateObject("ADODB.RecordSet")
    Set rstConfiguracaoNota.ActiveConnection = CnnConexao
    rstConfiguracaoNota.Open sqlConfiguracaoNota, , adOpenKeyset, adCmdTable
    AxEmitirNFe = False
    With rstConfiguracaoNota
         If .RecordCount > 0 Then
            AxEmitirNFe = !FlagGerarNFeEncerrarContrato
         End If
    End With
    If AxEmitirNFe Then
            If MsgBox("Deseja Gerar a Nota de Retorno de Remessa?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Nota de Retorno...") = vbNo Then GoTo GoSToNotaRetorno
            
            FaturamentoNfe.Show
            FaturamentoNfe.txtContrato.Text = F_Zero(txtContrato.Text, 5)
            FaturamentoNfe.CboNaturezaOperacao.id = 69
            FaturamentoNfe.CboTipoOperacao.id = 2
            FaturamentoNfe.cboTipoOperacaoDestino.id = 1
            FaturamentoNfe.txtInformacoesComplementaresContribuinte.Text = "Obra " & comboObra.Text & vbCrLf & "Contrato: " & F_Zero(txtContrato.Text, 5) & vbCrLf & "Periodo Locação: " & actDataInicioContrato.Text & " a " & txtVencimentoLocacao.Text & vbCrLf & "Devolução referente a nota fiscal de Remessa: " & txtNotaFiscal.Text
            SToExit
    Else
        GerarComprovante
    End If

GoSToNotaRetorno:
      S_EndOFMessage
End Sub
Private Sub SAcessorios(argID As Long)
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
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 5) = 0
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 6) = 0
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 7) = 0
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

                 'se este pedido gerou uma receita, será excluida e lançada novamente
                 'CnnConexao.Execute "Delete * from Financeiro_Financas Where ID_Pedido = " & vrtIDOrcamento.Text

                 Dim SqlViewFinanceiro As String
                 Dim rstFinanceiro As New ADODB.Recordset
                 Dim CountDetalhes As Integer

             Let SqlViewFinanceiro = "Select * From Financeiro_Financas " & _
                                     "Where Financeiro_Financas.FlagOperacao= True " & _
                                     "Order by Financeiro_Financas.ID_Financas"
            Set rstFinanceiro = CreateObject("ADODB.RecordSet")
            Set rstFinanceiro.ActiveConnection = CnnConexao
            rstFinanceiro.Open SqlViewFinanceiro, , adOpenKeyset, adCmdTable
            With rstFinanceiro
                 For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
                     If Trim(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
                           .AddNew
                           !ID_Empresa = EmpresaID
                           !DataCadastro = Date
                           !ID_Estabelecimento = comboCliente.id
                           !ID_TipoDocumento = 9
                           !Documento = IIf(axUltimaFatura = 0, Null, axUltimaFatura)
                           !NotaFiscal = IIf(axUltimaFatura = 0, Null, axUltimaFatura)
                           !Tipo = Trim(TipoFaturaFinanceiro)
                           !ID_SubGrupo = ComboSubGrupo.id
                           !ID_FormaPagamento = ComboFormaPagamento.id
                           !Valor = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0) = vbNullString, 0, CDbl(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)))
                           !DataPrevisao = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
                           !DataVencimento = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
                           !ID_Banco = ComboBanco.id
                           If FlagBaixaReceita And txtCondicoesPagamento.Text = "0" Then
                              !DataPagamento = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
                              !ValorPago = CDbl(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0))
                              !FlagStatus = True
                           Else
                              !DataPagamento = Null
                              !ValorPago = 0
                              !FlagStatus = False
                           End If
                           
                           !Objeto = actDataInicioContrato.Text & " A " & txtVencimentoLocacao.Text
                           !ID_Pedido = vrtIDOrcamento.Text
                           !FlagOperacao = True
                           'IIf(txtCondicoesPagamento.Text = "0", True, False)
                           If EmpresaCNPJ = "" Then
                           
                           End If
                           .Update
                           .Requery
                     End If
                  Next
            End With
                      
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

Private Sub SRenovacaoContrato()

         On Error GoTo GoSToSaveRenovaContrato
         'SConsisteRenovacao
         If MsgBox("Confirma Renovação do Contrato?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                    "Renovação de Contrato.") = vbNo Then GoTo GoSToSaveRenovaContrato
                 If Not FOrcamento("ClienteRenovacao") Then GoTo GoSToSaveRenovaContrato
                 If Not FOrcamento("ObraRenovacao") Then GoTo GoSToSaveRenovaContrato
                 If Not FOrcamento("EstoquRenovacao") Then GoTo GoSToSaveRenovaContrato
                 If Not FOrcamento("DataInicioRenovacao") Then GoTo GoSToSaveRenovaContrato
                 If Not FOrcamento("DiasRenovacao") Then GoTo GoSToSaveRenovaContrato
                 If Not FOrcamento("DataFimRenovacao") Then GoTo GoSToSaveRenovaContrato
                 If Not FOrcamento("ContratoRenovacao") Then GoTo GoSToSaveRenovaContrato
                 
                 StoAbrirTabelasAuxiliares
                
                 Dim txtSubContratoRenovar As String
                 
                 'pega o ultimo contrato e utiliza os dados dele
                 Dim rstContratosLancados As New ADODB.Recordset
                 Dim cmdContratosLancados As New ADODB.Command
               
                 Set cmdContratosLancados.ActiveConnection = CnnConexao
                     cmdContratosLancados.CommandText = "SP_ReturnContratosRenovacao"
                 Set rstContratosLancados = cmdContratosLancados.Execute(, txtContratoRenovar.Text, adCmdStoredProc)
                 With rstContratosLancados
                       If .RecordCount > 0 Then
                           .MoveFirst
                       Else
                           S_ErroBox "Não foi encontrado o Contrato Informado para renovação.", _
                                     "Renovação cancelada.", _
                                     "Validação de Campos"
                           Exit Sub
                       End If
                  End With
                  'Marcando Contratos Renovados
                  Dim SQLRenovar As String
                  SQLRenovar = "Update Vendas_Orcamentos set FlagRenovado = true " & _
                               " Where Contrato = '" & txtContratoRenovar.Text & "'"
                  CnnConexao.Execute SQLRenovar
                                       
                  Dim rstCalcularPrecoPeloPeriodo As New ADODB.Recordset
                  Dim sqlCalcularPrecoPeloPeriodo As String
                  Dim axCalcularPrecoPeloPeriodo As Boolean
                  
                 
                 Let sqlCalcularPrecoPeloPeriodo = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                                   "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
            
                Set rstCalcularPrecoPeloPeriodo = CreateObject("ADODB.RecordSet")
                Set rstCalcularPrecoPeloPeriodo.ActiveConnection = CnnConexao
                    rstCalcularPrecoPeloPeriodo.Open sqlCalcularPrecoPeloPeriodo, , adOpenKeyset, adCmdTable
                axCalcularPrecoPeloPeriodo = False
                With rstCalcularPrecoPeloPeriodo
                     If .RecordCount > 0 Then
                        axCalcularPrecoPeloPeriodo = !FlagCalcularPrecoPeloPeriodo
                     End If
                End With
        
                  With rstOrcamento
                      
                           .AddNew
                           !ID_Empresa = EmpresaID
                           !ID_Cliente = rstContratosLancados!ID_Cliente
                           !ID_Obra = rstContratosLancados!ID_Obras
                           !Elaborado = rstContratosLancados!Elaborado
                           !Situacao = "RENOVAÇÃO"
                           !CondicoesPagamento = rstContratosLancados!CondicoesPagamento
                           !ID_Vendedor = rstContratosLancados!ID_Vendedor
                           !ID_SubGrupo = 75   'subgrupo Renovação
                           !ID_Banco = 0
                           !Contrato = txtContratoRenovar.Text    '
                           !subcontrato = F_Zero(Trim(Str(Val(rstContratosLancados!subcontrato) + 1)), 2)
                           !DataInicioContrato = IIf(Trim(actDataInicioRenovacao.Text) = vbNullString, Null, actDataInicioRenovacao.Text)
                           !DiasContrato = IIf(Trim(txtDiasRenovacao.Text) = vbNullString, Null, txtDiasRenovacao.Text)
                           !DataVencimentoLocacao = IIf(Trim(txtVencimentoRenovacao.Text) = vbNullString, Null, txtVencimentoRenovacao.Text)
                           !Observacao = IIf(Trim(rstContratosLancados!Observacao) = vbNullString, Null, rstContratosLancados!Observacao)
                           !SubLocacao = IIf(Trim(rstContratosLancados!SubLocacao) = vbNullString, Null, rstContratosLancados!SubLocacao)
                           !ValorDesconto = CDbl(IIf(Trim(rstContratosLancados!ValorDesconto) = vbNullString, "0", rstContratosLancados!ValorDesconto))
                           !TotalEquipamento = CDbl(IIf(Trim(rstContratosLancados!TotalEquipamento) = vbNullString, "0", rstContratosLancados!TotalEquipamento))
                           !TotalAcessorios = CDbl(IIf(Trim(rstContratosLancados!TotalAcessorios) = vbNullString, "0", rstContratosLancados!TotalAcessorios))
                           !TotalOrcamento = CDbl(IIf(Trim(rstContratosLancados!TotalOrcamento) = vbNullString, "0", rstContratosLancados!TotalOrcamento))
                           !FretePorConta = rstContratosLancados!FretePorConta
                           !DataEntrega = IIf(Trim(rstContratosLancados!DataEntrega) = vbNullString, Null, rstContratosLancados!DataEntrega)
                           !ID_Transportadora = rstContratosLancados!ID_Transportadora
                           !ID_NaturezaOperação = rstContratosLancados!ID_NaturezaOperação
                           !ValorFrete = 0  ' CDbl(IIf(Trim(rstContratosLancados!ValorFrete) = vbNullString, "0", rstContratosLancados!ValorFrete))
                           !ValorSeguro = 0  'CDbl(IIf(Trim(rstContratosLancados!ValorSeguro) = vbNullString, "0", rstContratosLancados!ValorSeguro))
                           !Comprador = IIf(Trim(rstContratosLancados!Comprador) = vbNullString, Null, rstContratosLancados!Comprador)
                           !ObservacaoFatura = IIf(Trim(rstContratosLancados!ObservacaoFatura) = vbNullString, Null, rstContratosLancados!ObservacaoFatura)
                           !LocalEntrega = IIf(Trim(rstContratosLancados!LocalEntrega) = vbNullString, Null, rstContratosLancados!LocalEntrega)
                           !NumeroFatura = vbNullString
                           !FlagFaturaUnificada = False
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                           Let IDOrcamento = !ID_Orcamento
                           vrtIDOrcamento.Text = !ID_Orcamento
                           txtSubContratoRenovar = Str(Val(rstContratosLancados!subcontrato) + 1)
               End With
               
               S_Message "Gravando os detalhes do Pedido"
               Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
               Dim ValorUnitario As Double
               Dim QuantidadeDevolvida As Integer
               Dim rstEquipamentos As New ADODB.Recordset
               Dim cmdEquipamentos As New ADODB.Command
         
               Set cmdEquipamentos.ActiveConnection = CnnConexao
                   cmdEquipamentos.CommandText = "SP_ReturnContratosRenovacaoEquipamentos"
               Set rstEquipamentos = cmdEquipamentos.Execute(, MSHFlexGridRenovacao.TextMatrix(1, 0), adCmdStoredProc)
               With rstEquipamentos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                            QuantidadeDevolvida = 0
                            ValorUnitario = 0
                            If Not IsNull(!QuantidadeDevolvida) Then QuantidadeDevolvida = !QuantidadeDevolvida
                            If Not IsNull(!ID_Equipamento) And (!quantidade - QuantidadeDevolvida) > 0 Then
                                    If axCalcularPrecoPeloPeriodo Then
                                       ValorUnitario = FReturnValorFaixa(!ID_Equipamento, txtDiasRenovacao.Text)
                                       If ValorUnitario = 0 Then ValorUnitario = !Valor
                                    Else
                                        ValorUnitario = !Valor
                                    End If
                                    rstOrcamentoEquipamento.AddNew
                                    rstOrcamentoEquipamento!ID_Empresa = EmpresaID
                                    rstOrcamentoEquipamento!ID_Orcamento = IDOrcamento
                                    rstOrcamentoEquipamento!ID_Equipamento = !ID_Equipamento
                                    rstOrcamentoEquipamento!Codigo = !Codigo
                                    rstOrcamentoEquipamento!Descricao = !Descricao
                                    rstOrcamentoEquipamento!Patrimonio = !Patrimonio
                                    rstOrcamentoEquipamento!UnidadeMedida = !UnidadeMedida
                                    rstOrcamentoEquipamento!Preco = !Preco
                                    rstOrcamentoEquipamento!quantidade = !quantidade - QuantidadeDevolvida
                                    rstOrcamentoEquipamento!QuantidadeDevolvida = 0
                                    rstOrcamentoEquipamento!Valor = Replace(Replace(ValorUnitario, ".", ""), ",", ".")
                                    rstOrcamentoEquipamento!Desconto = 0
                                    rstOrcamentoEquipamento!Total = (!quantidade - QuantidadeDevolvida) * ValorUnitario
                                    rstOrcamentoEquipamento!DataCadastro = Date
                                    rstOrcamentoEquipamento.Update
                                    rstOrcamentoEquipamento.Requery
                                    
                                    
                                    Dim AxContratoRenovar As String
                                    AxContratoRenovar = txtContratoRenovar.Text & "/" & txtSubContratoRenovar
                                    
                                    CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Pedido = " & vrtIDOrcamento.Text & ", " & _
                                                       " ID_Obra = " & rstContratosLancados!ID_Obras & ", " & _
                                                       " ID_Cliente = " & rstContratosLancados!ID_Cliente & ", " & _
                                                       " Contrato = '" & AxContratoRenovar & "' " & _
                                                       " Where ID_Produto = " & !ID_Equipamento & " and Patrimonio = '" & !Patrimonio & "'"
                                                       
                            
                            End If
                            .MoveNext
                          Loop
                     End If
                      
               End With
               rstOrcamentoEquipamento.Close
               
               
               Rem *** CARREGANDO ACESSÓRIOS ***
               Dim rstAcessorios As New ADODB.Recordset
               Dim CmdAcessorios As New ADODB.Command
         
               Set CmdAcessorios.ActiveConnection = CnnConexao
                   CmdAcessorios.CommandText = "SP_ReturnContratosRenovacaoAcessorios"
               Set rstAcessorios = CmdAcessorios.Execute(, MSHFlexGridRenovacao.TextMatrix(1, 0), adCmdStoredProc)
               With rstAcessorios
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                QuantidadeDevolvida = 0
                                If Not IsNull(!QuantidadeDevolvida) Then QuantidadeDevolvida = !QuantidadeDevolvida
                          
                                rstOrcamentoAcessorios.AddNew
                                rstOrcamentoAcessorios!ID_Empresa = EmpresaID
                                rstOrcamentoAcessorios!ID_Orcamento = IDOrcamento
                                rstOrcamentoAcessorios!ID_Acessorio = !ID_Acessorio
                                rstOrcamentoAcessorios!Codigo = !Codigo
                                rstOrcamentoAcessorios!Descricao = !Descricao
                                rstOrcamentoAcessorios!Unidade = !Unidade
                                rstOrcamentoAcessorios!quantidade = !quantidade - QuantidadeDevolvida
                                rstOrcamentoAcessorios!Valor = IIf(IsNull(!Valor), 0, !Valor)
                                rstOrcamentoAcessorios!Desconto = 0
                                rstOrcamentoAcessorios!Total = !Valor * (!quantidade - QuantidadeDevolvida)
                                rstOrcamentoAcessorios!DataCadastro = Date
                                rstOrcamentoAcessorios.Update
                                .MoveNext
                          Loop
                     End If
                      
               End With
               rstOrcamentoAcessorios.Close
               rstOrcamento.Close
               Set rstOrcamento = Nothing
               
               Set rstOrcamento = CreateObject("ADODB.RecordSet")
               Set rstOrcamento.ActiveConnection = CnnConexao
               rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
                 
               MsgBox "Renovação de Contrato Realizada com Sucesso!", vbExclamation + vbOKOnly, "Renovação de Contrato"
               FrameRenovacao.Visible = False
               rstOrcamento.MoveLast
               SToLoad
               SToSave True
               S_EndOFMessage
               Exit Sub
               
               
GoSToSaveRenovaContrato:
         MsgBox "Erro na Renovação de Contrato. Entre em contato com o suporte tecnico!", vbExclamation + vbOKOnly, "Problemas na Renovação de Contrato"
         S_EndOFMessage
End Sub

Private Sub SCadastroCliente()
        Dim rstCadastroCliente As New ADODB.Recordset
        Dim rstClienteExiste  As New ADODB.Recordset
        Dim IDAdicaoCliente As Integer
        SqlView = "Select * from Cadastro_Clientes Where Cnpj = '" & txtCnpjCliente.Text & "'"
        rstClienteExiste.Open SqlView, CnnConexao, adOpenKeyset, adCmdTable
        With rstClienteExiste
             If Not .EOF Then
                 MsgBox "Esse cliente já consta no Banco de Dados!", vbExclamation + vbOKOnly, "Consiste Dados"
                 Exit Sub
             End If
        End With
        
        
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
               comboCliente.id = IDAdicaoCliente
        End If
        
        comboCliente.SetFocus
        
GoSToCadastroCliente:
 
End Sub


Private Sub SCadastroObra()
        Dim CadastrarEstabelecimento As String
        Dim rstCadastroObra As New ADODB.Recordset
        Dim ProximoCodigo As String
        Dim IDAdicao As Integer
        
        If Trim(TxtNomeObra.Text) <> vbNullString Then
               rstCadastroObra.Open "Select * From Vendas_CadastroObras Where ((Vendas_CadastroObras.FlagExclusao)=False)", CnnConexao, adOpenKeyset, adCmdTable
               With rstCadastroObra
                      .AddNew
                      !ID_Cliente = comboCliente.id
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
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   SGradeEncerramento
                   Do While Not .EOF
                       If !ID_Equipamento > 0 Then
                           If !QuantidadeDevolvida < !quantidade Then
                                    CountForItens = CountForItens + 1
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 0) = !ID_Equipamento
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGridEncerramento.TextMatrix(MSHFlexGridEncerramento.Rows - 1, 3) = IIf(IsNull(!Patrimonio), vbNullString, !Patrimonio)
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
       If TxtIDOrdemServico.Text = vbNullString Then SGravarOrdemServico
         
       Sleep 3000
        
       If rstOrdemServico.RecordCount > 0 Then rstOrcamento.MoveFirst
       rstOrdemServico.Find "ID_OrdemServico = " & TxtIDOrdemServico.Text
       If Not rstOrcamento.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptOrdemServico.rpt")

                        Set pCrystalDatabase = pCrystalReport.DataBase
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = "{Eventos_OrdemServico.FlagExclusao}=False " & _
                                                                " and {Eventos_OrdemServico.ID_OrdemServico} = " & TxtIDOrdemServico.Text & _
                                                                " and {Eventos_OrdemServicoItens.ID_OrdemServico} = " & TxtIDOrdemServico.Text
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
Private Sub SGravarOrdemServico()

                        Dim IdOS As Long
                        Dim sqlOrdemServico As String
                       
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
                                     Let sqlOrdemServico = "Select * From Eventos_OrdemServico " & _
                                                           "Where FlagExclusao =False " & _
                                                           "order by ID_OrdemServico"
                              
                              
                                    Set rstOrdemServico = CreateObject("ADODB.RecordSet")
                                    Set rstOrdemServico.ActiveConnection = CnnConexao
                                        rstOrdemServico.Open sqlOrdemServico, , adOpenKeyset, adCmdTable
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
                                                  TxtIDOrdemServico.Text = IdOS
                                         End With
                                       
                                         With MSHFlexGridEncerramento
                                             For CountFor = 1 To .Rows - 1
                                                 If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                                                        .Col = 1
                                                        .Row = CountFor
                                                        If .CellBackColor = vbGreen Then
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
                   Dim sqlUltimoContrato As String
                   Dim rstContratoExiste As New ADODB.Recordset
                   Dim sqlContratoExiste As String
                   Dim ContratoExiste As Boolean
                   Dim Contador As Integer
                   
                   Let sqlUltimoContrato = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                           "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"

                   'Verifica se Proximo Numero de Contrato existe no banco de dados
                   
                   Set rstUltimoContrato = CreateObject("ADODB.RecordSet")
                   Set rstUltimoContrato.ActiveConnection = CnnConexao
                   rstUltimoContrato.Open sqlUltimoContrato, , adOpenKeyset, adCmdTable
                   Contador = 1
                   Do While True
                        With rstUltimoContrato
                                If .RecordCount > 0 Then
                                   .MoveLast: .MoveFirst
                                   txtContrato.Text = Val(!UltimoContrato) + Contador
                                   txtContrato.Text = F_Zero(Str(txtContrato.Text), 5)
                                   
                                   Let sqlContratoExiste = "Select Contrato From Vendas_Orcamentos " & _
                                                           "Where Contrato = '" & txtContrato.Text & "'"
                                                           
                                   Set rstContratoExiste = CreateObject("ADODB.RecordSet")
                                   Set rstContratoExiste.ActiveConnection = CnnConexao
                                       rstContratoExiste.Open sqlContratoExiste, , adOpenKeyset, adCmdTable
                                   If rstContratoExiste.RecordCount = 0 Then
                                      CnnConexao.Execute "Update Vendas_ConfiguracaoFaturamento set UltimoContrato = '" & txtContrato.Text & "'"
                                      txtSubContrato.Text = "01"
                                      Exit Do
                                   Else
                                      Contador = Contador + 1
                                   End If
                                Else
                                   Exit Do
                                End If
                       End With
                   Loop
End Sub

Private Sub GerarBoletos()

'Rotina para gerar os boletos

         On Error GoTo errorGerarBoleto
         
         If MsgBox("Deseja Realmente Gerar Boleto para este Contrato?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Gerar Boleto...") = vbNo Then GoTo GoSToNaoGerarBoleto
         
          S_Message "Gerando dados para o boleto..."
         
         CedenteCodigoBanco = ""
         CedenteAgencia = ""
         CedenteAgenciaDV = ""
         CedenteConta = ""
         CedenteContaDV = ""
         CedenteCarteira = ""
         CedenteConvenio = ""
         CedenteCNPJCPF = ""
         CedenteNome = ""
         CedenteEndereco = ""
         CedenteNumero = ""
         CedenteBairro = ""
         CedenteCEP = ""
         CedenteCidade = ""
         CedenteUF = ""
         ComplementoEmpresa = ""

       
         Dim iCont As Integer
         
         ReDim BoletoNumDocumento(iCont)
         ReDim BoletoNossoNumero(iCont)
         ReDim BoletoDataDocumento(iCont)
         ReDim BoletoVencimento(iCont)
         ReDim BoletoValor(iCont)
         ReDim BoletoJurosDia(iCont)
         ReDim BoletoDesconto(iCont)
         ReDim BoletoAcrescimo(iCont)
         ReDim BoletoParcela(iCont)
         ReDim BoletoParcelaTotal(iCont)
         ReDim BoletoMensagem(iCont)
         ReDim BoletoInstrucao1(iCont)
         ReDim BoletoInstrucao2(iCont)
         ReDim BoletoDataJurosMora(iCont)
         ReDim BoletoTipoMulta(iCont)
         ReDim BoletoMulta(iCont)
         ReDim BoletoCarteira(iCont)
         
        'Dados do Sacado
         ReDim SacadoCNPJCPF(iCont)
         ReDim SacadoRazaoSocial(iCont)
         ReDim SacadoEndereco(iCont)
         ReDim SacadoEnderecoNumero(iCont)
         ReDim SacadoComplemento(iCont)
         ReDim SacadoBairro(iCont)
         ReDim SacadoCidade(iCont)
         ReDim SacadoCEP(iCont)
         ReDim SacadoUF(iCont)
         ReDim SacadoEmail(iCont)
         ReDim SacadoAvalista(iCont)
  
         ComplementoEmpresa = vbNullString

        'Dados da Empresa
         Dim rstEmpresa As New ADODB.Recordset
         Dim cmdEmpresa As New ADODB.Command
         Set cmdEmpresa.ActiveConnection = CnnConexao
             cmdEmpresa.CommandText = "SP_ReturnCadastroEmpresas"
         Set rstEmpresa = cmdEmpresa.Execute(, Array(EmpresaID), adCmdStoredProc)
         With rstEmpresa
              If .RecordCount > 0 Then
                 .MoveFirst
                 If Not IsNull(!CNPJ) Then CedenteCNPJCPF = !CNPJ
                 If Not IsNull(!Nome) Then CedenteNome = !Nome
                 If Not IsNull(!Endereco) Then CedenteEndereco = !Endereco
                 If Not IsNull(!numero) Then CedenteNumero = !numero
                 If Not IsNull(!Bairro) Then CedenteBairro = !Bairro
                 If Not IsNull(!cep) Then CedenteCEP = !cep
                 If Not IsNull(!Cidade) Then CedenteCidade = !Cidade
                 If Not IsNull(!Estado) Then CedenteUF = !Estado
              End If
         End With

         'Dados do Cliente
         Dim rstCedente As New ADODB.Recordset
         Dim cmdCedente As New ADODB.Command
         Set cmdCedente.ActiveConnection = CnnConexao
             cmdCedente.CommandText = "SP_ReturnCadastroClientes"
         Set rstCedente = cmdCedente.Execute(, comboCliente.id, adCmdStoredProc)

         With rstCedente
              If .RecordCount > 0 Then
                 .MoveFirst
                 If Not IsNull(!CNPJ) Then SacadoCNPJCPF(iCont) = !CNPJ
                 If Not IsNull(!Nome) Then SacadoRazaoSocial(iCont) = !Nome
                 If Not IsNull(!Endereco) Then SacadoEndereco(iCont) = !Endereco
                 If Not IsNull(!numero) Then SacadoEnderecoNumero(iCont) = !numero
                 If Not IsNull(!Complemento) Then
                     SacadoComplemento(iCont) = !Complemento
                 Else
                     SacadoComplemento(iCont) = ""
                 End If
                 If Not IsNull(!Bairro) Then SacadoBairro(iCont) = !Bairro
                 If Not IsNull(!Cidade) Then SacadoCidade(iCont) = !Cidade
                 If Not IsNull(!cep) Then SacadoCEP(iCont) = !cep
                 If Not IsNull(!Estado) Then SacadoUF(iCont) = !Estado
                 If Not IsNull(!email) Then
                     SacadoEmail(iCont) = !email
                 Else
                     SacadoEmail(iCont) = ""
                 End If
              End If
         End With

         Dim rstBancos As New ADODB.Recordset
         Dim cmdBancos As New ADODB.Command

         Set cmdBancos.ActiveConnection = CnnConexao
             cmdBancos.CommandText = "SP_ReturnBoletosBanco"
         Set rstBancos = cmdBancos.Execute(, ComboBanco.id, adCmdStoredProc)
         With rstBancos
              If .RecordCount > 0 Then

                  If Not IsNull(!numero) Then CedenteCodigoBanco = !numero
                  If Not IsNull(!Agencia) Then CedenteAgencia = !Agencia
                  If Not IsNull(!DigitoAgencia) Then CedenteAgenciaDV = !DigitoAgencia
                  If Not IsNull(!ContaCorrente) Then CedenteConta = !ContaCorrente
                  If Not IsNull(!Digito) Then CedenteContaDV = !Digito
                  If Not IsNull(!CodigoCedente) Then CedenteCarteira = !Carteira
                  If Not IsNull(!CodigoCedente) Then CedenteConvenio = !CodigoCedente
                  'CedenteConvenio = 1
                  CedenteCNPJCPF = EmpresaCNPJ
                  CedenteNome = EmpresaNome
                  If Not IsNull(!InicioNossoNumero) Then BoletoNossoNumero(iCont) = !InicioNossoNumero
                  If Not IsNull(txtFatura.Text) Then BoletoNumDocumento(iCont) = txtFatura.Text
                  If Not IsNull(actDataInicioContrato.Text) Then BoletoDataDocumento(iCont) = Format(actDataInicioContrato.Text, "yyyy/mm/dd")
                  If Not IsNull(MSHFlexGridPagamento.TextMatrix(1, 1)) Then BoletoVencimento(iCont) = Format(MSHFlexGridPagamento.TextMatrix(1, 1), "yyyy/mm/dd")
                  If Not IsNull(LabelTotalOrcamento.Caption) Then BoletoValor(iCont) = LabelTotalOrcamento.Caption
                  BoletoDesconto(iCont) = "0,00"
                  BoletoAcrescimo(iCont) = "0,00"
                  BoletoParcela(iCont) = "1"
                  If Not IsNull(MSHFlexGridPagamento.TextMatrix(1, 1)) Then BoletoDataJurosMora(iCont) = Format(MSHFlexGridPagamento.TextMatrix(1, 1), "yyyy/mm/dd")
                  BoletoParcelaTotal(iCont) = "1"
                  
                  BoletoTipoMulta(iCont) = "2"
                  If Not IsNull(!Multa) Then BoletoMulta(iCont) = !Multa
                  If Not IsNull(!JurosDiarios) Then BoletoJurosDia(iCont) = !JurosDiarios
                  BoletoAcrescimo(iCont) = "0,00"
                  
                  If Not IsNull(!Carteira) Then BoletoCarteira(iCont) = !Carteira
                  If Not IsNull(!InformacaoCaixa1) Then BoletoMensagem(iCont) = !InformacaoCaixa1
                  If Not IsNull(!InformacaoCaixa2) Then BoletoInstrucao1(iCont) = !InformacaoCaixa2
                  If Not IsNull(!InformacaoCaixa3) Then BoletoInstrucao2(iCont) = !InformacaoCaixa3
                  
                  SacadoAvalista(iCont) = ""
              End If
         End With
         
         S_Message "Verificando dados..."
         
         If Not FConsisteBoleto("Fatura") Then Exit Sub
         If Not FConsisteBoleto("Banco") Then Exit Sub
         If Not FConsisteBoleto("Empresa") Then Exit Sub
         If Not FConsisteBoleto("Cliente") Then Exit Sub

         'Trata Ação do botão
         Set objBoleto = New BoletoDLL.cBoleto
         'iRetorno = objBoleto.GerarDadosBoleto(CedenteCodigoBanco, CedenteAgencia, CedenteAgenciaDV, CedenteConta, CedenteContaDV, CedenteCarteira, CedenteConvenio, CedenteCNPJCPF, CedenteNome, BoletoNossoNumero, BoletoNumeroDocumento, Format(BoletoVencimento, "yyyy/mm/dd"), BoletoValor, bolAgenciaCedente, bolNossoNumero, bolLinhaDigitavel, bolCodigoBarras, "1", "5e44f70e6476534d09d42cf47d76c7d06800a9ccefe2c21cd8cabe4dd81d18e0", "08852298000170")

         S_Message "Gerando dados para o boleto..."
         'iRetorno = objBoleto.GerarDadosBoleto(CedenteCodigoBanco, CedenteAgencia, CedenteAgenciaDV, CedenteConta, CedenteContaDV, CedenteCarteira, CedenteConvenio, CedenteCNPJCPF, CedenteNome, BoletoNossoNumero(iCont), BoletoNumDocumento(iCont), Format(Date + 30, "yyyy/mm/dd"), BoletoValor(iCont), bolAgenciaCedente, bolNossoNumero, bolLinhaDigitavel, bolCodigoBarras, "1", "fdf053e90e570f7141456a0a4e3c1c921a12f168e1cff685a703865818f35d15", "08852298000170")
         iRetorno = objBoleto.GerarDadosBoleto(CedenteCodigoBanco, CedenteAgencia, CedenteAgenciaDV, CedenteConta, CedenteContaDV, CedenteCarteira, CedenteConvenio, CedenteCNPJCPF, CedenteNome, BoletoNossoNumero(iCont), BoletoNumDocumento(iCont), Format(Date + 30, "yyyy/mm/dd"), BoletoValor(iCont), bolAgenciaCedente, bolNossoNumero, bolLinhaDigitavel, bolCodigoBarras, "1", rstEmpresa!LicencaDLL, "08852298000170")
     
         S_Message "Aguarde, imprimindo boleto..."
         
         Select Case CedenteCodigoBanco
                Case "237"  ' Bradesco
                        iRetorno = objBoleto.ImprimirVariosSacados3(CLng(CedenteCodigoBanco), CedenteAgencia, CedenteAgenciaDV, CedenteConta, CedenteContaDV, CedenteCarteira, CedenteConvenio, CedenteCNPJCPF, CedenteNome, CedenteEndereco, CedenteNumero, "", CedenteBairro, CedenteCEP, CedenteCidade, CedenteUF, BoletoNossoNumero(), BoletoNumDocumento(), BoletoDataDocumento(), BoletoVencimento(), BoletoValor(), eTipoImpressao_bolPadrao, 5, BoletoTipoMulta(), BoletoMulta(), 90, BoletoJurosDia(), BoletoDesconto(), SacadoCNPJCPF(), SacadoRazaoSocial(), SacadoEndereco(), SacadoEnderecoNumero(), SacadoComplemento(), SacadoBairro(), SacadoCidade(), SacadoCEP(), SacadoUF(), SacadoEmail(), SacadoAvalista(), _
                                                                BoletoMensagem(), BoletoInstrucao1(), BoletoInstrucao2(), BoletoAcrescimo(), "DM", False, "", BoletoParcela(), BoletoParcelaTotal(), BoletoDataJurosMora(), "N", "3", rstEmpresa!LicencaDLL, "08852298000170")

                Case "033"  ' Santander
                        iRetorno = objBoleto.ImprimirVariosSacados3(CLng(CedenteCodigoBanco), CedenteAgencia, CedenteAgenciaDV, CedenteConta, CedenteContaDV, CedenteCarteira, CedenteConvenio, CedenteCNPJCPF, CedenteNome, CedenteEndereco, CedenteNumero, "", CedenteBairro, CedenteCEP, CedenteCidade, CedenteUF, BoletoNossoNumero(), BoletoNumDocumento(), BoletoDataDocumento(), BoletoVencimento(), BoletoValor(), eTipoImpressao_bolPadrao, 5, BoletoTipoMulta(), BoletoMulta(), 90, BoletoJurosDia(), BoletoDesconto(), SacadoCNPJCPF(), SacadoRazaoSocial(), SacadoEndereco(), SacadoEnderecoNumero(), SacadoComplemento(), SacadoBairro(), SacadoCidade(), SacadoCEP(), SacadoUF(), SacadoEmail(), SacadoAvalista(), _
                                                                BoletoMensagem(), BoletoInstrucao1(), BoletoInstrucao2(), BoletoAcrescimo(), "DM", False, "", BoletoParcela(), BoletoParcelaTotal(), BoletoDataJurosMora(), "N", "3", rstEmpresa!LicencaDLL, "08852298000170")
                Case "748"   'Sicredi
                     'iRetorno = objBoleto.EnviaEmail(748, "1441", "1", "34015", "3", "112", "340153", txtCNPJCedente.Text, "NOME DO CEDENTE LTDA", "LOGRADOURO", "S/N", "", "BAIRRO", "99999-999", "CIDADE", "SP", "123", "123 1/1", Format(Date, "yyyy/mm/dd"), Format(Date + 30, "yyyy/mm/dd"), "50,00", eTipoImpressao_bolPadrao, 5, 2, 90, "1,00", "0,00", "111.111.111-11", "NOME PAGADOR", "ENDERECO", "BAIRRO", "CIDADE", "99999-999", "SP", txtEmailDestinatario.Text, "", "", "", "", "0,00", "DM", "smtp.gmail.com", 587, "nferondosoft@gmail.com", "1234rondo", "ekklesiasoft@gmail.com", "Exemplo Boleto Sicredi", "Email de exemplo de envio via DLL Boleto EkklesiaSoft.", True, "", "", True, True, "1", Format(Date + 30, "yyyy/mm/dd"), "N", 2, txtLicencaDLL.Text, txtCNPJSoftHouse.Text)
                     iRetorno = objBoleto.ImprimirVariosSacados3(748, CedenteAgencia, CedenteAgenciaDV, CedenteConta, CedenteContaDV, CedenteCarteira, CedenteConvenio, CedenteCNPJCPF, CedenteNome, CedenteEndereco, CedenteNumero, "", CedenteBairro, CedenteCEP, CedenteCidade, CedenteUF, BoletoNossoNumero(), BoletoNumDocumento(), BoletoDataDocumento(), BoletoVencimento(), BoletoValor(), eTipoImpressao_bolPadrao, 5, BoletoTipoMulta(), BoletoMulta(), 90, BoletoJurosDia(), BoletoDesconto(), SacadoCNPJCPF(), SacadoRazaoSocial(), SacadoEndereco(), SacadoEnderecoNumero(), SacadoComplemento(), SacadoBairro(), SacadoCidade(), SacadoCEP(), SacadoUF(), SacadoEmail(), SacadoAvalista(), _
                                                                BoletoMensagem(), BoletoInstrucao1(), BoletoInstrucao2(), BoletoAcrescimo(), "DM", False, "", BoletoParcela(), BoletoParcelaTotal(), BoletoDataJurosMora(), "N", "3", rstEmpresa!LicencaDLL, "08852298000170")
         End Select
         
         CnnConexao.Execute "Update Vendas_Orcamentos Set " & _
                            " Boleto = '" & BoletoNossoNumero(0) & "'" & _
                            ",DataBoleto = '" & Date & "'" & _
                            ",FlagBoleto = true " & _
                            " where ID_Orcamento = " & vrtIDOrcamento.Text
         
         CnnConexao.Execute "Update Cadastro_Bancos Set " & _
                            " InicioNossoNumero = '" & CStr(CLng(BoletoNossoNumero(iCont) + 1)) & "'" & _
                            " where ID_Bancos = " & ComboBanco.id
         
         
         CnnConexao.Execute "Update Financeiro_Financas Set " & _
                            " Boleto = '" & BoletoNossoNumero(0) & "'" & _
                            ",DataBoleto = '" & Date & "'" & _
                            " where ID_Pedido = " & vrtIDOrcamento.Text
         Exit Sub

errorGerarBoleto:
     MsgBox Err.Description, vbCritical + vbOKOnly, "ERRO"
     Err.Clear
     
GoSToNaoGerarBoleto:
     S_EndOFMessage
End Sub

Private Sub GerarBoletosNew()
'Dim iCont As Integer
'
'    On Error GoTo deuErro
'    Dim BoletoNumDocumento() As String, BoletoNossoNumero() As String, BoletoDataDocumento() As String, BoletoVencimento() As String, BoletoValor() As String, BoletoAcrescimo() As String, BoletoMensagem() As String, BoletoInstrucao1() As String, BoletoInstrucao2() As String
'    Dim BoletoJurosDia() As String, BoletoDesconto() As String, BoletoParcela() As String, BoletoParcelaTotal() As String, BoletoDataJurosMora() As String, BoletoTipoOcorrencia() As String, BoletoTipoMulta() As String, BoletoMulta() As String
'    Dim SacadosCNPJCPF() As String, SacadosRazaoSocial() As String, SacadosEndereco() As String, SacadosEnderecoNumero() As String, SacadosComplemento() As String, SacadosBairro() As String, SacadosCidade() As String, SacadosCEP() As String, SacadosUF() As String, SacadosEmail() As String, SacadosAvalista() As String
'
'    Dim bolAgenciaCedente As String, bolNossoNumero As String, bolLinhaDigitavel As String, bolCodigoBarras As String, vRetorno As String, BoletoDiasProtesto As Double
'
'    ReDim BoletoNumDocumento(iCont)
'    ReDim BoletoNossoNumero(iCont)
'    ReDim BoletoDataDocumento(iCont)
'    ReDim BoletoVencimento(iCont)
'    ReDim BoletoValor(iCont)
'    ReDim BoletoJurosDia(iCont)
'    ReDim BoletoDesconto(iCont)
'    ReDim BoletoAcrescimo(iCont)
'    ReDim BoletoParcela(iCont)
'    ReDim BoletoParcelaTotal(iCont)
'    ReDim BoletoMensagem(iCont)
'    ReDim BoletoInstrucao1(iCont)
'    ReDim BoletoInstrucao2(iCont)
'    ReDim BoletoDataJurosMora(iCont)
'    'Dados do Sacado
'    ReDim SacadosCNPJCPF(iCont)
'    ReDim SacadosRazaoSocial(iCont)
'    ReDim SacadosEndereco(iCont)
'    ReDim SacadosEnderecoNumero(iCont)
'    ReDim SacadosComplemento(iCont)
'    ReDim SacadosBairro(iCont)
'    ReDim SacadosCidade(iCont)
'    ReDim SacadosCEP(iCont)
'    ReDim SacadosUF(iCont)
'    ReDim SacadosEmail(iCont)
'    ReDim SacadosAvalista(iCont)
'
'    'Dados do Boleto
'    BoletoNumDocumento(iCont) = "123 1/1"
'    BoletoNossoNumero(iCont) = "123"
'    BoletoDataDocumento(iCont) = Format(Date, "yyyy/mm/dd")
'    BoletoVencimento(iCont) = Format(Date + 30, "yyyy/mm/dd")
'    BoletoValor(iCont) = "50,00"
'    BoletoJurosDia(iCont) = "1,00"
'    BoletoDesconto(iCont) = "0,00"
'    BoletoAcrescimo(iCont) = "0,00"
'    BoletoParcela(iCont) = "1"
'    BoletoParcelaTotal(iCont) = "1"
'    BoletoMensagem(iCont) = ""
'    BoletoInstrucao1(iCont) = ""
'    BoletoInstrucao2(iCont) = ""
'    BoletoDataJurosMora(iCont) = Format(Date + 30, "yyyy/mm/dd")
'    'Dados do Sacado
'    SacadosCNPJCPF(iCont) = "111.111.111-11"
'    SacadosRazaoSocial(iCont) = "NOME DO PAGADOR"
'    SacadosEndereco(iCont) = "ENDERECO"
'    SacadosEnderecoNumero(iCont) = "S/N"
'    SacadosComplemento(iCont) = ""
'    SacadosBairro(iCont) = "BAIRRO"
'    SacadosCidade(iCont) = "CIDADE"
'    SacadosCEP(iCont) = "99999-999"
'    SacadosUF(iCont) = "SP"
'    SacadosEmail(iCont) = "ekklesiasoft@gmail.com"
'    SacadosAvalista(iCont) = ""
'
'     Set objBoleto = New BoletoDLL.cBoleto
'
'     iRetorno = objBoleto.GerarDadosBoleto(237, "1150", "9", "1840", "6", "09", "1840", "11.306.319/0001-66", "NOME DO CEDENTE LTDA", "123", "123 1/1", Format(Date + 30, "yyyy/mm/dd"), "50,00", bolAgenciaCedente, bolNossoNumero, bolLinhaDigitavel, bolCodigoBarras, "1", "5e44f70e6476534d09d42cf47d76c7d06800a9ccefe2c21cd8cabe4dd81d18e0", "08852298000170")
'
'    iRetorno = objBoleto.ImprimirVariosSacados2(237, "1150", "9", "1840", "6", "09", "1840", "11.306.319/0001-66", "NOME DO CEDENTE LTDA", "LOGRADOURO", "S/N", "", "BAIRRO", "99999-999", "CIDADE", "SP", BoletoNossoNumero(), BoletoNumDocumento(), BoletoDataDocumento(), BoletoVencimento(), BoletoValor(), eTipoImpressao_bolPadrao, 5, "2,00", 90, BoletoJurosDia(), BoletoDesconto(), SacadosCNPJCPF(), SacadosRazaoSocial(), SacadosEndereco(), SacadosEnderecoNumero(), SacadosComplemento(), SacadosBairro(), SacadosCidade(), SacadosCEP(), SacadosUF(), SacadosEmail(), SacadosAvalista(), _
'                                                BoletoMensagem(), BoletoInstrucao1(), BoletoInstrucao2(), BoletoAcrescimo(), "DM", False, "", BoletoParcela(), BoletoParcelaTotal(), BoletoDataJurosMora(), "N", "3", "5e44f70e6476534d09d42cf47d76c7d06800a9ccefe2c21cd8cabe4dd81d18e0", "08852298000170")
'
'   Exit Sub
'
'deuErro:
'  MsgBox Err.Description, vbCritical + vbOKOnly, "ERRO"
'  Err.Clear
End Sub

Private Function FDadosCliente() As String
         On Error GoTo errorDadosCliente
         Dim rstClientes As New ADODB.Recordset
         Dim cmdClientes As New ADODB.Command
           
         Set cmdClientes.ActiveConnection = CnnConexao
             cmdClientes.CommandText = "SP_ReturnBoletosCliente"
         Set rstClientes = cmdClientes.Execute(, comboCliente.id, adCmdStoredProc)
         With rstClientes
              If .RecordCount > 0 Then
                 If Not IsNull(!Nome) Then NomeCliente = !Nome
                 If Not IsNull(!CNPJ) Then CNPJ = !CNPJ
                 If Not IsNull(!Endereco) Then Endereco = !Endereco
                 If Not IsNull(!numero) Then numero = !numero
                 If Not IsNull(!Complemento) Then Complemento = !Complemento
                 If Not IsNull(!cep) Then cep = !cep
                 If Not IsNull(!Cidade) Then Cidade = !Cidade
                 If Not IsNull(!Bairro) Then Bairro = !Bairro
                 If Not IsNull(!Estado) Then Estado = !Estado
              End If
         End With
         rstClientes.Close
         FDadosCliente = CNPJ & "|" & F_ChangerAccentHTML(Left(NomeCliente, 50)) & "|" & F_ChangerAccentHTML(Endereco) & "|" & numero & "|" & F_ChangerAccentHTML(Complemento) & "|" & cep & "|" & F_ChangerAccentHTML(Cidade) & "|" & F_ChangerAccentHTML(Bairro) & "|" & Estado
         
errorDadosCliente:
        S_EndOFMessage
End Function
Private Function FConsisteBoleto(aField As String) As Boolean
        Dim Flag As Boolean
        
        Let Flag = True
        
        Select Case aField
               Case "Fatura"
                    If txtFatura.Text = vbNullString Then
                          S_ErroBox "Este contrato não foi faturado ainda.", _
                                    "Gere a Fatura e depois o Boleto. Nesta ordem.", _
                                    "Validações de Campos"
                          Flag = False
                    End If
               Case "Banco"
                    If Trim(ComboBanco.id) = 0 Then
                          S_ErroBox "Banco não informado para gerar os boletos", _
                                    "Informe um banco para gerar os boletos", _
                                    "Validações de Campos"
                          Flag = False
                    End If
                    If CedenteCodigoBanco = "" Or CedenteAgencia = "" Or CedenteAgenciaDV = "" Or CedenteConta = "" Or CedenteContaDV = "" Or CedenteCarteira = "" Or CedenteConvenio = "" Or _
                       BoletoNossoNumero(0) = "" Or BoletoNumDocumento(0) = "" Or BoletoDataDocumento(0) = "" Or BoletoVencimento(0) = "" Or BoletoValor(0) = "" Or BoletoMulta(0) = "" Or BoletoJurosDia(0) = "" Then
                         S_ErroBox "Há informações no cadastro do banco em branco. Impossibilitando a emissão do boleto", _
                                   "Verifique o cadastro do banco e atualize seus dados.", _
                                   "Validações de Campos"
                          Flag = False
                    End If
               Case "Empresa"
                     If IsNull(CedenteCNPJCPF) Or IsNull(CedenteNome) Or IsNull(CedenteEndereco) Or IsNull(CedenteNumero) Or IsNull(CedenteBairro) Or IsNull(CedenteCEP) Or IsNull(CedenteCidade) Or IsNull(CedenteUF) Then
                          S_ErroBox "Há informações em branco do Cedente", _
                                    "Verifique todos os dados da Empresa", _
                                    "Validações de Campos"
                          Flag = False
                    End If
                    
               Case "Cliente"
               
                 If SacadoCNPJCPF(0) = "" Or SacadoRazaoSocial(0) = "" Or SacadoEndereco(0) = "" Or SacadoEnderecoNumero(0) = "" Or SacadoBairro(0) = "" Or SacadoCidade(0) = "" Or SacadoCEP(0) = "" Or SacadoUF(0) = "" Then
                          S_ErroBox "Há informações em branco do Cliente que impossibilitam a emissão do boleto", _
                                    "Verifique o cadastro do Cliente", _
                                    "Validações de Campos"
                          Flag = False
                 
                 End If
        End Select
        
        If Not Flag Then
           Select Case aField
                  Case "Fatura": txtCondicoesPagamento.SetFocus
                  Case "Banco": ComboBanco.SetFocus
                  Case "Empresa": ComboBanco.SetFocus
                  Case "Cliente": ComboBanco.SetFocus
           End Select
        End If
        FConsisteBoleto = Flag
End Function


Private Function FAtualizaNossoNumero(NroBanco) As Long
        Dim NossoNumero As Long
        
On Error GoTo ErrAtualizaNossoNumero
        
       NossoNumero = CnnConexao.Execute("Select InicioNossoNumero from Cadastro_Bancos where Id_bancos=" + CStr(ComboBanco.id))(0).Value
       NossoNumero = NossoNumero + 1
       CnnConexao.Execute "Update Cadastro_Bancos set InicioNossoNumero = " & NossoNumero & _
                          " Where ID_Bancos = " & ComboBanco.id
                 
       FAtualizaNossoNumero = NossoNumero
       Exit Function
       
ErrAtualizaNossoNumero:
                FAtualizaNossoNumero = 1
End Function

Private Sub EquipamentosTempRelatorio()
         'carregar os equipamentos e acessorios num só arquivo
        
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstTempEquipamentos As New ADODB.Recordset
         Dim cmdTempEquipamentos As New ADODB.Command
         Dim quantidade As Double
         
         Set cmdTempEquipamentos.ActiveConnection = CnnConexao
             cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstTempEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            If !Codigo <> vbNullString Then
                                     If !QuantidadeDevolvida > 0 Then
                                         quantidade = !quantidade - !QuantidadeDevolvida
                                     Else
                                       quantidade = !quantidade
                                     End If
                                    If quantidade > 0 Then
                                           CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Patrimonio, Unidade, Quantidade, Unitario, Total, ValorEquipamento) " & _
                                                              "Values " & _
                                                              "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Patrimonio & "', '" & !UnidadeMedida & "', " & Replace(quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ", " & Replace(Replace(!Preco, ".", ""), ",", ".") & ")"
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
         Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(IDOrcamento, EmpresaID), adCmdStoredProc)
         With rstTempAcessorios
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Do While Not .EOF
                         If !Codigo <> vbNullString Then
                                If !QuantidadeDevolvida > 0 Then
                                      quantidade = !quantidade - !QuantidadeDevolvida
                                Else
                                       quantidade = !quantidade
                                End If
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total, ValorEquipamento) " & _
                                                       "Values " & _
                                                       "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Unidade & "', " & Replace(quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ", " & Replace(Replace(!ValorReposicao, ".", ""), ",", ".") & ")"
                          End If
                          .MoveNext
                 Loop
              End If
              .Requery
              .Close
              Set rstTempAcessorios = Nothing
              Set cmdTempAcessorios = Nothing
         End With
End Sub

Private Function FReturnValorReposicaoEquipamentos(argEquipamento As Integer, argPatrimonio As String) As Currency
        Dim rstValorReposicaoEquipamento As New ADODB.Recordset
        Dim cmdValorReposicaoEquipamento As New ADODB.Command
        
        Set cmdValorReposicaoEquipamento.ActiveConnection = CnnConexao
            cmdValorReposicaoEquipamento.CommandText = "SPVendas_ReturnProdutosValorReposicao"
        Set rstValorReposicaoEquipamento = cmdValorReposicaoEquipamento.Execute(, Array(argEquipamento, argPatrimonio), adCmdStoredProc)
        With rstValorReposicaoEquipamento
             If .RecordCount > 0 Then
                 If Not IsNull(!ValorVenda) Then FReturnValorReposicaoEquipamentos = !ValorVenda
                 Exit Function
             End If
        End With
        FReturnValorReposicaoEquipamentos = 0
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

Private Sub SConfiguracaoFaturamento()
        Dim rstConfiguracaoFaturamento As New ADODB.Recordset
            
        Let SqlView = "Select * From Vendas_ConfiguracaoFaturamento " & _
                               "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
         
         Set rstConfiguracaoFaturamento = CreateObject("ADODB.RecordSet")
         Set rstConfiguracaoFaturamento.ActiveConnection = CnnConexao
             rstConfiguracaoFaturamento.Open SqlView, , adOpenKeyset, adCmdTable
         With rstConfiguracaoFaturamento
                  If .RecordCount > 0 Then
                     .MoveLast: .MoveFirst
                     If !FlagPrazoLocacaoInclusive Then
                         FlagPrazoLocacaoInclusive = True
                     Else
                         FlagPrazoLocacaoInclusive = False
                     End If
                  End If
         End With
         rstConfiguracaoFaturamento.Close
End Sub


