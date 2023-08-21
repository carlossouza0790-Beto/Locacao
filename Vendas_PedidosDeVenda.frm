VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form VendasPedidosDeVenda 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pedidos de Venda"
   ClientHeight    =   9195
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   17175
   Icon            =   "Vendas_PedidosDeVenda.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9195
   ScaleWidth      =   17175
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameGerarDuplicata 
      Height          =   8175
      Left            =   0
      TabIndex        =   152
      Top             =   8880
      Visible         =   0   'False
      Width           =   17175
      Begin VB.TextBox txtDescricaoFatura 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   1500
         Left            =   3480
         MultiLine       =   -1  'True
         TabIndex        =   153
         Tag             =   "C"
         Top             =   6120
         Width           =   8895
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   31
         Left            =   9840
         TabIndex        =   154
         ToolTipText     =   "Gerar Fatura Serie R"
         Top             =   1920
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
         Picture         =   "Vendas_PedidosDeVenda.frx":0C9A
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   32
         Left            =   3960
         TabIndex        =   155
         ToolTipText     =   "Gerar Fatura Serie F"
         Top             =   2040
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
         Picture         =   "Vendas_PedidosDeVenda.frx":0EA3
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   33
         Left            =   6960
         TabIndex        =   156
         ToolTipText     =   "Sair Sem Gerar Fatura"
         Top             =   4560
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
         Picture         =   "Vendas_PedidosDeVenda.frx":1055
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
         ForeColor       =   &H000000FF&
         Height          =   360
         Left            =   3480
         TabIndex        =   158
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
         TabIndex        =   157
         Top             =   720
         Width           =   6045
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
      Height          =   4695
      Left            =   3240
      TabIndex        =   131
      Top             =   8640
      Visible         =   0   'False
      Width           =   10575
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
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   8040
         TabIndex        =   139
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
         TabIndex        =   138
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
         TabIndex        =   137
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
         TabIndex        =   136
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
         TabIndex        =   135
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
         TabIndex        =   134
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
         TabIndex        =   133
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
         TabIndex        =   132
         Tag             =   "C"
         ToolTipText     =   "Informe o Nome da Obra"
         Top             =   840
         Width           =   5895
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   22
         Left            =   8760
         TabIndex        =   140
         ToolTipText     =   "Sair "
         Top             =   3000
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
         Picture         =   "Vendas_PedidosDeVenda.frx":124C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   23
         Left            =   6600
         TabIndex        =   141
         ToolTipText     =   "Liberar Aumento de Crédito"
         Top             =   3000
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
         Picture         =   "Vendas_PedidosDeVenda.frx":13AB
         BackColor       =   14215660
      End
      Begin MSMask.MaskEdBox MasCepObra 
         Height          =   300
         Left            =   1755
         TabIndex        =   142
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   11
         Left            =   8565
         TabIndex        =   151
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   10
         Left            =   8910
         TabIndex        =   150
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   6
         Left            =   240
         TabIndex        =   149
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   8
         Left            =   5340
         TabIndex        =   148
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   5
         Left            =   1185
         TabIndex        =   147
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   9
         Left            =   1005
         TabIndex        =   146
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   4
         Left            =   645
         TabIndex        =   145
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
         ForeColor       =   &H000000C0&
         Height          =   375
         Left            =   2880
         TabIndex        =   144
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   38
         Left            =   960
         TabIndex        =   143
         Top             =   840
         Width           =   630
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
      Height          =   4695
      Left            =   3240
      TabIndex        =   103
      Top             =   8520
      Visible         =   0   'False
      Width           =   10575
      Begin VB.TextBox txtTelefoneCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   20
         TabIndex        =   114
         ToolTipText     =   "Informe Telefone do Cliente"
         Top             =   3000
         Width           =   2175
      End
      Begin VB.TextBox txtCelularCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6195
         MaxLength       =   20
         TabIndex        =   113
         ToolTipText     =   "Informe Celular do Cliente"
         Top             =   3000
         Width           =   2175
      End
      Begin VB.TextBox txtCnpjCliente 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   20
         TabIndex        =   112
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
         TabIndex        =   111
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
         TabIndex        =   110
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
         TabIndex        =   109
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
         TabIndex        =   108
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
         TabIndex        =   107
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
         TabIndex        =   106
         ToolTipText     =   "Informe o Bairro do Cliente"
         Top             =   2640
         Width           =   2175
      End
      Begin VB.TextBox txtCidadeCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6195
         MaxLength       =   50
         TabIndex        =   105
         ToolTipText     =   "Informe a Cidade do Cliente"
         Top             =   2640
         Width           =   2175
      End
      Begin VB.TextBox txtEstadoCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   2
         TabIndex        =   104
         ToolTipText     =   "Informe o Estado do Cliente"
         Top             =   2640
         Width           =   735
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   24
         Left            =   8880
         TabIndex        =   115
         ToolTipText     =   "Sair "
         Top             =   3720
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
         Picture         =   "Vendas_PedidosDeVenda.frx":16C5
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   25
         Left            =   6720
         TabIndex        =   116
         ToolTipText     =   "Liberar Aumento de Crédito"
         Top             =   3720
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
         Picture         =   "Vendas_PedidosDeVenda.frx":1824
         BackColor       =   14215660
      End
      Begin MSMask.MaskEdBox MaskCepCliente 
         Height          =   300
         Left            =   1755
         TabIndex        =   117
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Left            =   720
         TabIndex        =   130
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Left            =   5400
         TabIndex        =   129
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   18
         Left            =   480
         TabIndex        =   128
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   31
         Left            =   5640
         TabIndex        =   127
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   17
         Left            =   960
         TabIndex        =   126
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
         ForeColor       =   &H000000C0&
         Height          =   375
         Left            =   2880
         TabIndex        =   125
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   16
         Left            =   645
         TabIndex        =   124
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   15
         Left            =   1005
         TabIndex        =   123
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   14
         Left            =   1185
         TabIndex        =   122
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   13
         Left            =   5340
         TabIndex        =   121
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   12
         Left            =   240
         TabIndex        =   120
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   3
         Left            =   8910
         TabIndex        =   119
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
         ForeColor       =   &H000000C0&
         Height          =   240
         Index           =   2
         Left            =   8565
         TabIndex        =   118
         Top             =   2640
         Width           =   765
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7455
      Left            =   15600
      ScaleHeight     =   7455
      ScaleWidth      =   1455
      TabIndex        =   48
      Top             =   120
      Width           =   1455
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   840
         TabIndex        =   49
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
         Picture         =   "Vendas_PedidosDeVenda.frx":1B3E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   840
         TabIndex        =   50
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
         Picture         =   "Vendas_PedidosDeVenda.frx":1D16
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   51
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
         Picture         =   "Vendas_PedidosDeVenda.frx":1F1F
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   52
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
         Picture         =   "Vendas_PedidosDeVenda.frx":211C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   53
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
         Picture         =   "Vendas_PedidosDeVenda.frx":2325
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   54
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
         Picture         =   "Vendas_PedidosDeVenda.frx":250C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   55
         ToolTipText     =   "Limpar os campos para uma  nova  Ordem de Serviço."
         Top             =   4080
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Novo    "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_PedidosDeVenda.frx":2697
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   56
         ToolTipText     =   "Sair do Pedido"
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Sair       "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_PedidosDeVenda.frx":287C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   57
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
         Picture         =   "Vendas_PedidosDeVenda.frx":2A73
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   58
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
         Picture         =   "Vendas_PedidosDeVenda.frx":2C7F
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   12
         Left            =   0
         TabIndex        =   59
         ToolTipText     =   "Gerar NFe"
         Top             =   4800
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   " NFe    "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_PedidosDeVenda.frx":2E59
         BackColor       =   14215660
      End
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
      TabIndex        =   47
      Top             =   8520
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
      TabIndex        =   46
      Top             =   8520
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   7815
      Left            =   13080
      TabIndex        =   30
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
         TabIndex        =   31
         ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
         Top             =   1560
         Width           =   2055
      End
      Begin VB.Label LabelTotalFreteSeguro 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "Verdana"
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
         TabIndex        =   45
         Top             =   6240
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Frete/Seguro"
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
         Index           =   26
         Left            =   120
         TabIndex        =   44
         Top             =   6000
         Width           =   2115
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
         TabIndex        =   43
         Top             =   1320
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
         TabIndex        =   42
         Top             =   255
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
         Left            =   120
         TabIndex        =   41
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
         TabIndex        =   40
         ToolTipText     =   "Data atual do orçamento."
         Top             =   1080
         Width           =   2070
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Equipamentos:"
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
         Index           =   6
         Left            =   120
         TabIndex        =   39
         Top             =   4920
         Width           =   2265
      End
      Begin VB.Label LabelTotalEquipamento 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "Verdana"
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
         TabIndex        =   38
         Top             =   5160
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Acessórios:"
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
         Index           =   9
         Left            =   120
         TabIndex        =   37
         Top             =   5520
         Width           =   1890
      End
      Begin VB.Label LabelTotalAcessorio 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "Verdana"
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
         TabIndex        =   36
         Top             =   5685
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Pedido:"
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
         Index           =   10
         Left            =   120
         TabIndex        =   35
         Top             =   7035
         Width           =   1440
      End
      Begin VB.Label LabelTotalOrcamento 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "Verdana"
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
         TabIndex        =   34
         Top             =   7200
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Desconto"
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
         Index           =   36
         Left            =   120
         TabIndex        =   33
         Top             =   6480
         Width           =   1650
      End
      Begin VB.Label LabelTotalDesconto 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "Verdana"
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
         TabIndex        =   32
         Top             =   6720
         Width           =   2010
      End
   End
   Begin VB.Frame FrameOrcamento 
      Height          =   2535
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12975
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   8280
         Picture         =   "Vendas_PedidosDeVenda.frx":300B
         Style           =   1  'Graphical
         TabIndex        =   17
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
         TabIndex        =   16
         Tag             =   "C"
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox txtObservação 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1080
         MaxLength       =   255
         TabIndex        =   15
         ToolTipText     =   "Observação"
         Top             =   2040
         Width           =   6735
      End
      Begin VB.TextBox txtEstado 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8400
         MaxLength       =   2
         TabIndex        =   14
         Tag             =   "C"
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox txtCidade 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   4560
         MaxLength       =   50
         TabIndex        =   13
         Tag             =   "C"
         Top             =   960
         Width           =   3255
      End
      Begin VB.TextBox txtEndereço 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1080
         MaxLength       =   50
         TabIndex        =   12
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
         TabIndex        =   11
         Tag             =   "C"
         Top             =   960
         Width           =   2415
      End
      Begin VB.Frame FrameFatura 
         ForeColor       =   &H00808080&
         Height          =   855
         Left            =   9720
         TabIndex        =   7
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
            TabIndex        =   9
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
            Left            =   1800
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   8
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Fatura"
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
            Index           =   15
            Left            =   120
            TabIndex        =   160
            Top             =   120
            Width           =   570
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data"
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
            Left            =   1800
            TabIndex        =   10
            Top             =   120
            Width           =   435
         End
      End
      Begin VB.Frame Frame2 
         ForeColor       =   &H00808080&
         Height          =   855
         Left            =   9720
         TabIndex        =   3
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
            TabIndex        =   5
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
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
            TabIndex        =   4
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
            Top             =   360
            Width           =   975
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Nota Fiscal"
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
            Index           =   11
            Left            =   120
            TabIndex        =   159
            Top             =   120
            Width           =   1020
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data"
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
            Left            =   1800
            TabIndex        =   6
            Top             =   120
            Width           =   435
         End
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   3
         Left            =   7845
         Picture         =   "Vendas_PedidosDeVenda.frx":53DD
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Cadastro Rápido de Obras"
         Top             =   1320
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   2
         Left            =   7845
         Picture         =   "Vendas_PedidosDeVenda.frx":77AF
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Cadastro Rápido de Clientes"
         Top             =   240
         Width           =   375
      End
      Begin SimpleCombo.Combo comboCliente 
         Height          =   315
         Left            =   1080
         TabIndex        =   18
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
         TabIndex        =   19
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
         TabIndex        =   20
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
         TabIndex        =   29
         Top             =   600
         Width           =   330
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
         TabIndex        =   28
         Top             =   2040
         Width           =   540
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
         TabIndex        =   27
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
         Left            =   3720
         TabIndex        =   26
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
         TabIndex        =   25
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
         TabIndex        =   24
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
         TabIndex        =   23
         Top             =   1680
         Width           =   1020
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
         TabIndex        =   22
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
         TabIndex        =   21
         Top             =   240
         Width           =   765
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5655
      Left            =   0
      TabIndex        =   60
      Top             =   2640
      Width           =   13005
      _ExtentX        =   22939
      _ExtentY        =   9975
      _Version        =   393216
      TabHeight       =   520
      ForeColor       =   8421504
      TabCaption(0)   =   "Equipamentos"
      TabPicture(0)   =   "Vendas_PedidosDeVenda.frx":9B81
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "LabelOrcamento(7)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "LabelOrcamento(0)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "LabelOrcamento(35)"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "LabelOrcamento(25)"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "LabelOrcamento(21)"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "MSHFlexGridAcessorios"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "MSHFlexGridOrcamento"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "txtValorDesconto"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "txtValorSeguro"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "txtValorFrete"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).ControlCount=   10
      TabCaption(1)   =   "Condições de Pagamento"
      TabPicture(1)   =   "Vendas_PedidosDeVenda.frx":9B9D
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "LabelOrcamento(16)"
      Tab(1).Control(1)=   "LabelOrcamento(20)"
      Tab(1).Control(2)=   "LabelEstoque(7)"
      Tab(1).Control(3)=   "LabelEstoque(4)"
      Tab(1).Control(4)=   "LabelEstoque(8)"
      Tab(1).Control(5)=   "mcroundbuttonMenu(26)"
      Tab(1).Control(6)=   "ComboBanco"
      Tab(1).Control(7)=   "ComboNaturezaOperacao"
      Tab(1).Control(8)=   "ComboSubGrupo"
      Tab(1).Control(9)=   "mcroundbuttonMenu(14)"
      Tab(1).Control(10)=   "mcroundbuttonMenu(13)"
      Tab(1).Control(11)=   "MSHFlexGridPagamento"
      Tab(1).Control(12)=   "txtCondicoesPagamento"
      Tab(1).ControlCount=   13
      TabCaption(2)   =   "Frete Obra"
      TabPicture(2)   =   "Vendas_PedidosDeVenda.frx":9BB9
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame4"
      Tab(2).ControlCount=   1
      Begin VB.TextBox txtValorFrete 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   4920
         MaxLength       =   20
         TabIndex        =   100
         ToolTipText     =   "Valor do Frete"
         Top             =   5160
         Width           =   1335
      End
      Begin VB.TextBox txtValorSeguro 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   285
         Left            =   8400
         MaxLength       =   20
         TabIndex        =   99
         ToolTipText     =   "Valor do Seguro"
         Top             =   5160
         Width           =   1335
      End
      Begin VB.TextBox txtValorDesconto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   11520
         MaxLength       =   20
         TabIndex        =   97
         ToolTipText     =   "Dias para"
         Top             =   5160
         Width           =   1335
      End
      Begin VB.TextBox txtCondicoesPagamento 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   -69720
         MaxLength       =   20
         TabIndex        =   80
         ToolTipText     =   "Condições de Pagamento"
         Top             =   600
         Width           =   3255
      End
      Begin VB.Frame Frame4 
         Height          =   4215
         Left            =   -74880
         TabIndex        =   61
         Top             =   360
         Width           =   12735
         Begin VB.TextBox txtPedidoCliente 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1920
            MaxLength       =   15
            TabIndex        =   71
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
            TabIndex        =   70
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
            ForeColor       =   &H00404040&
            Height          =   615
            Left            =   6000
            TabIndex        =   67
            Top             =   240
            Width           =   3135
            Begin VB.OptionButton OptSeguro 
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
               ForeColor       =   &H00808080&
               Height          =   255
               Index           =   1
               Left            =   2160
               TabIndex        =   69
               Top             =   225
               Width           =   855
            End
            Begin VB.OptionButton OptSeguro 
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
               ForeColor       =   &H00808080&
               Height          =   315
               Index           =   0
               Left            =   1200
               TabIndex        =   68
               Top             =   225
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
            ForeColor       =   &H00404040&
            Height          =   615
            Left            =   9360
            TabIndex        =   64
            Top             =   240
            Width           =   3135
            Begin VB.OptionButton OptFrete 
               Caption         =   "Destinatário"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00808080&
               Height          =   315
               Index           =   0
               Left            =   120
               TabIndex        =   66
               Top             =   240
               Value           =   -1  'True
               Width           =   1575
            End
            Begin VB.OptionButton OptFrete 
               Caption         =   "Emitente"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00808080&
               Height          =   255
               Index           =   1
               Left            =   1920
               TabIndex        =   65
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
            TabIndex        =   63
            ToolTipText     =   "Local de Entrega"
            Top             =   2400
            Width           =   8505
         End
         Begin VB.TextBox txtObservacaoFatura 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1920
            MaxLength       =   100
            TabIndex        =   62
            ToolTipText     =   "Observação Fatura"
            Top             =   2040
            Width           =   8505
         End
         Begin rdActiveDate.ActiveDate ActDataEntrega 
            Height          =   315
            Left            =   1920
            TabIndex        =   72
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
            TabIndex        =   73
            ToolTipText     =   "Transportadora"
            Top             =   960
            Width           =   8535
            _ExtentX        =   15055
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
            Left            =   345
            TabIndex        =   79
            Top             =   1320
            Width           =   1485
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
            TabIndex        =   78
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
            TabIndex        =   77
            Top             =   2400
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
            TabIndex        =   76
            Top             =   2040
            Width           =   1260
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
            TabIndex        =   75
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
            TabIndex        =   74
            Top             =   600
            Width           =   1710
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridOrcamento 
         Height          =   2175
         Left            =   120
         TabIndex        =   81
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
         Height          =   1815
         Left            =   120
         TabIndex        =   82
         ToolTipText     =   "Grade de Acessórios. Clique duas vezes para excluir."
         Top             =   3240
         Width           =   12780
         _ExtentX        =   22543
         _ExtentY        =   3201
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
         TabIndex        =   83
         ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
         Top             =   2160
         Width           =   4500
         _ExtentX        =   7938
         _ExtentY        =   2355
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
         Height          =   615
         Index           =   13
         Left            =   -71280
         TabIndex        =   84
         ToolTipText     =   "Imprime a Fatura"
         Top             =   3600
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
         Picture         =   "Vendas_PedidosDeVenda.frx":9BD5
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   14
         Left            =   -68400
         TabIndex        =   85
         ToolTipText     =   "Consulta a Fatura"
         Top             =   3600
         Width           =   1935
         _ExtentX        =   3413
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
         Picture         =   "Vendas_PedidosDeVenda.frx":A4AF
         BackColor       =   14215660
      End
      Begin SimpleCombo.Combo ComboSubGrupo 
         Height          =   315
         Left            =   -69720
         TabIndex        =   86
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
      Begin SimpleCombo.Combo ComboNaturezaOperacao 
         Height          =   315
         Left            =   -69720
         TabIndex        =   87
         ToolTipText     =   "Transportadora"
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
      Begin SimpleCombo.Combo ComboBanco 
         Height          =   315
         Left            =   -69720
         TabIndex        =   88
         ToolTipText     =   "Inform o Banco para o Financeiro"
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   26
         Left            =   -65760
         TabIndex        =   89
         ToolTipText     =   "Gerar Boleto"
         Top             =   3480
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
         Picture         =   "Vendas_PedidosDeVenda.frx":A9AE
         BackColor       =   14215660
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Frete:"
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
         Left            =   3720
         TabIndex        =   102
         Top             =   5160
         Width           =   1185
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
         Left            =   6960
         TabIndex        =   101
         Top             =   5160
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
         Index           =   35
         Left            =   10440
         TabIndex        =   98
         Top             =   5160
         Width           =   1020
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
         Left            =   -70470
         TabIndex        =   96
         Top             =   1320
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
         Left            =   -71310
         TabIndex        =   95
         Top             =   1680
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
         Left            =   -72000
         TabIndex        =   94
         Top             =   960
         Width           =   2220
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ex.: 15/28/35"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   20
         Left            =   -66240
         TabIndex        =   93
         Top             =   600
         Width           =   1320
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
         Left            =   -72360
         TabIndex        =   92
         Top             =   600
         Width           =   2580
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Equipamentos"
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
         Left            =   600
         TabIndex        =   91
         Top             =   360
         Width           =   11400
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Acessórios"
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
         Index           =   7
         Left            =   720
         TabIndex        =   90
         Top             =   2880
         Width           =   11400
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   15240
      TabIndex        =   161
      Top             =   8400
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
      Picture         =   "Vendas_PedidosDeVenda.frx":AE9D
      BackColor       =   16761024
      ForeColor       =   16764879
   End
End
Attribute VB_Name = "VendasPedidosDeVenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Dim fso As New FileSystemObject

Dim rstPedidosVendas As New ADODB.Recordset
Dim rstPedidosVendasEquipamentos As New ADODB.Recordset
Dim rstPedidosVendasAcessorios As New ADODB.Recordset
Dim rstOrdemServico As New ADODB.Recordset
Dim sqlOrcamento As String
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
Dim TipoGerarFatura As String
Dim sqlUltimaFatura As String
Dim FaturaCancelada As String
Dim DataFaturaCancelada As String
Dim FaturaUnificada As Boolean
Dim IDFaturaUnificada As Long
Dim IDFaturaUnificadaCancelada As Long
Dim ADataE As Date
Dim QtdeEquipamento As Integer

Private Sub SVerificaClienteBloqueado()
          Dim rstVerificaClienteBloqueado As New ADODB.Recordset
          Dim cmdVerificaClienteBloqueado As New ADODB.Command
            
            
          Set cmdVerificaClienteBloqueado.ActiveConnection = CnnConexao
              cmdVerificaClienteBloqueado.CommandText = "SP_ReturnSituacaoCliente"
          Set rstVerificaClienteBloqueado = cmdVerificaClienteBloqueado.Execute(, ComboCliente.id, adCmdStoredProc)
          With rstVerificaClienteBloqueado
               If .RecordCount > 0 Then
                  Do While Not .EOF
                      If !ID_Situacao = 2 Then
                            MsgBox "Cliente Bloqueado. Motivo " & !Motivo, vbExclamation + vbOKOnly, "Cliente com Bloqueio"
                            ComboCliente.SetFocus
                            Exit Sub
                      End If
                  Loop
               End If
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
End Sub
Private Sub SCombos()
        S_Message "Carregando clientes"
                  Dim rstClientes As New ADODB.Recordset
                  Dim cmdClientes As New ADODB.Command
                  
                  Set cmdClientes.ActiveConnection = CnnConexao
                      cmdClientes.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroCliente_Code", "SPVendas_ReturnCadastroCliente")
                  Set rstClientes = cmdClientes.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstClientes
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboCliente.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstClientes = Nothing
                       Set cmdClientes = Nothing
                  End With
                  
        S_Message "Carregando Obras"
                  Dim rstObra As New ADODB.Recordset
                  Dim cmdObra As New ADODB.Command
                  
                  Set cmdObra.ActiveConnection = CnnConexao
                      cmdObra.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroObras_Code", "SPVendas_ReturnCadastroObras")
                  Set rstObra = cmdObra.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstObra
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboObra.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstObra = Nothing
                       Set cmdObra = Nothing
                  End With
                  
        S_Message "Carregando Vendedores"
                  Dim rstVendedores As New ADODB.Recordset
                  Dim cmdVendedores As New ADODB.Command
                  
                  Set cmdVendedores.ActiveConnection = CnnConexao
                      cmdVendedores.CommandText = "Pesquisa_Representante"
                  Set rstVendedores = cmdVendedores.Execute(, , adCmdStoredProc)
                  With rstVendedores
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboVendedor.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstVendedores = Nothing
                       Set cmdVendedores = Nothing
                  End With
                  
         S_Message "Carregando Transportadoras"
                  Dim rstTransportadoras As New ADODB.Recordset
                  Dim cmdTransportadoras As New ADODB.Command
                  
                  Set cmdTransportadoras.ActiveConnection = CnnConexao
                      cmdTransportadoras.CommandText = "SP_Transportadora"
                  Set rstTransportadoras = cmdTransportadoras.Execute(, , adCmdStoredProc)
                  With rstTransportadoras
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboTransportadora.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstTransportadoras = Nothing
                       Set cmdTransportadoras = Nothing
                  End With
       
           S_Message "Carregando Natureza de Operação"
                  Dim rstNaturezaOperacao As New ADODB.Recordset
                  Dim cmdNaturezaOperacao As New ADODB.Command
                  
                  Set cmdNaturezaOperacao.ActiveConnection = CnnConexao
                      cmdNaturezaOperacao.CommandText = "SPReturn_TabelaNaturezaOperacao"
                  Set rstNaturezaOperacao = cmdNaturezaOperacao.Execute(, , adCmdStoredProc)
                  With rstNaturezaOperacao
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboNaturezaOperacao.DataArray = .GetRows(.RecordCount)
                          
                       End If
                       .Close
                       Set rstNaturezaOperacao = Nothing
                       Set cmdNaturezaOperacao = Nothing
                  End With
                  
      S_Message "Carregando SubGrupo"
                  Dim rstSubGrupo As New ADODB.Recordset
                  Dim cmdSubGrupo As New ADODB.Command
                  
                  Set cmdSubGrupo.ActiveConnection = CnnConexao
                      cmdSubGrupo.CommandText = "SPReturn_TabelaSubGrupo"
                  Set rstSubGrupo = cmdSubGrupo.Execute(, , adCmdStoredProc)
                  With rstSubGrupo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboSubGrupo.DataArray = .GetRows(.RecordCount)
                          
                       End If
                       .Close
                       Set rstSubGrupo = Nothing
                       Set cmdSubGrupo = Nothing
                  End With
      S_Message "Carregando Bancos..."
               Dim rstBancos As New ADODB.Recordset
               Dim cmdBancos As New ADODB.Command
               
               Set cmdBancos.ActiveConnection = CnnConexao
               cmdBancos.CommandText = "Pesquisa_Bancos"
               Set rstBancos = cmdBancos.Execute(, Array(EmpresaID), adCmdStoredProc)
               With rstBancos
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComboBanco.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstBancos = Nothing
                    Set cmdBancos = Nothing
                 End With
        S_EndOFMessage
End Sub

Private Sub SPosicionamento()
         On Error Resume Next
        
          With rstPedidosVendas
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
              With rstPedidosVendas
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "ID_PedidoVenda=" & Busca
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

Private Sub ChkDadosCliente_Click()
        If ChkDadosCliente.Value = 1 Then
                TxtNomeObra.Text = IIf(IsNull(ComboCliente.Text), vbNullString, ComboCliente.Text)
                txtEnderecoObra.Text = IIf(IsNull(txtEndereço.Text), vbNullString, txtEndereço.Text)
                txtNroObra.Text = IIf(IsNull(txtNroCliente.Text), vbNullString, txtNroCliente.Text)
                txtBairroObra.Text = IIf(IsNull(txtBairro.Text), vbNullString, txtBairro.Text)
                txtCidadeObra.Text = IIf(IsNull(txtCidade.Text), vbNullString, txtCidade.Text)
                txtEstadoObra.Text = IIf(IsNull(txtEstado.Text), vbNullString, txtEstado.Text)
                MasCepObra.Text = IIf(IsNull(ComboCliente.Column(8)), vbNullString, ComboCliente.Column(8))
                txtComplementoObra.Text = IIf(IsNull(ComboCliente.Column(9)), vbNullString, ComboCliente.Column(9))
                txtNroObra.Text = IIf(IsNull(ComboCliente.Column(10)), vbNullString, ComboCliente.Column(10))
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


Private Sub ComboBanco_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then ComboNaturezaOperacao.SetFocus
End Sub

Private Sub ComboNaturezaOperacao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
             If txtFatura.Text = vbNullString Then mcroundbuttonMenu(13).SetFocus
         End If
End Sub

Private Sub ComboSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboBanco.SetFocus
End Sub

Private Sub ComboTransportadora_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtPedidoCliente.SetFocus
End Sub

Private Sub ComboVendedor_GotFocus()
        WhereIm = False
End Sub

Private Sub ComboVendedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObservação.SetFocus
End Sub

Private Sub CommandButtonCadaster_Click(Index As Integer)
        Select Case Index
               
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
                      FrameCadastroClientes.Top = 1200
                      txtCnpjCliente.SetFocus
                     
               Case 3
                    If ComboCliente.id > 0 Then
                       FrameCadastroObras.Visible = True
                       FrameCadastroObras.Top = 1200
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
        mcroundbuttonMenu(7).Enabled = CDbl(LabelTotalOrcamento.Caption) > 0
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

Private Sub mcroundbuttonMenu_Click(Index As Integer)
       
        Dim rstControleSerieFaturas As New ADODB.Recordset
        Let sqlUltimaFatura = "Select * From Vendas_ConfiguracaoFaturamento " & _
                              "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
                
        
        Select Case Index
               Case 35: SToCancelaPedido
               Case 34: SToCancelaFatura
               Case 33: FrameGerarDuplicata.Visible = False
               Case 32: mcroundbuttonMenu(32).Enabled = False: SGerarFatura 1
               Case 31: mcroundbuttonMenu(31).Enabled = False: SGerarFatura 2
               Case 25: FrameCadastroClientes.Visible = False: SCadastroCliente
               Case 24: FrameCadastroClientes.Visible = False: ComboCliente.SetFocus
               Case 23: FrameCadastroObras.Visible = False: SCadastroObra
               Case 22: FrameCadastroObras.Visible = False: comboObra.SetFocus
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
                                End If
                          Else
                                SGerarFatura 1
                          End If
                     End With
                     mcroundbuttonMenu(13).Enabled = True
               Case 12
                       SCalculoTotalNaGrade
                      If vrtIDOrcamento.Text = vbNullString Then Exit Sub
                      
                      FaturamentoNfe.Show
                      FaturamentoNfe.txtPedidoVenda.Text = vrtIDOrcamento.Text
                      FaturamentoNfe.CboNaturezaOperacao.id = 341   ' "REMESSA DE BEM DO ATIVO IMOBILIZADO P/ USO FORA DO ESTABELECIMENTO"
                      FaturamentoNfe.cboTipoOperacaoDestino.id = 1
                      FaturamentoNfe.CboPesquisar.id = 1
                      FaturamentoNfe.txtInformacoesComplementaresContribuinte.Text = "Pedido Venda: " & vrtIDOrcamento.Text & " Obra " & comboObra.Text
                      SToExit
                      
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave False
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

        With MSHFlexGridAcessorios
             .Col = 1
             Let xExcluir = .Text

             If .Text = "" Then Exit Sub
             
             .Col = 2
             Let xExcluir = xExcluir & " - " & .Text

             If MsgBox(xExcluir & vbCrLf & "Deseja Realmente EXCLUIR este Acessório ?", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridOrcamento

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
                                            Dim cmdAcessorios As New ADODB.Command
                                            
                                            Set cmdAcessorios.ActiveConnection = CnnConexao
                                                cmdAcessorios.CommandText = "SPVendas_ReturnComponentes"
                                            Set rstAcessorios = cmdAcessorios.Execute(, Array(.TextMatrix(.Row, 1)), adCmdStoredProc)
                                            If rstAcessorios.RecordCount > 0 Then
                                               rstAcessorios.MoveLast
                                               rstAcessorios.MoveFirst
                                               .TextMatrix(.Row, 0) = rstAcessorios!ID_Componente
                                               .TextMatrix(.Row, 2) = IIf(IsNull(rstAcessorios!DescricaoResumida), vbNullString, rstAcessorios!DescricaoResumida)
                                               .TextMatrix(.Row, 3) = IIf(IsNull(rstAcessorios!Unidade), vbNullString, rstAcessorios!Unidade)
                                               .TextMatrix(.Row, 5) = Format(IIf(IsNull(rstAcessorios!Valor), vbNullString, rstAcessorios!Valor), cMaskCurrency)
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
                                             .TextMatrix(.Row, 6) = Format((IIf(.TextMatrix(.Row, 5) = vbNullString, 0, .TextMatrix(.Row, 5)) _
                                                                   * IIf(.TextMatrix(.Row, 4) = vbNullString, 0, .TextMatrix(.Row, 4))), cMaskCurrency)
                                             .Col = 6
                                             S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                          End If
                                    
                                     Case 6 'Total
                                         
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

Private Sub MSHFlexGridAcessorios_SelChange()
          'With MSHFlexGridAcessorios
              ' If .TextMatrix(.Row, 6) <> vbNullString Then
              '    S_ErroBox "Esta Mão de Obra foi marcado pela requisição: " & .TextMatrix(.Row, 6), _
              '              "Não poderá altera suas caracteristas.", _
              '              "Validação de Itens"
              '    .SetFocus
              '  Else
              '     If FlagAcessorio Then
              '        S_ErroBox "Não foi informado o valor no lançamento anterior.", _
              '                  "Informe o valor para o equipamento anterior (Veja linha acima)", _
              '                  "Validação de campo"
              '        .Row = IIf(.Row = 1, 1, .Row - 1)
              '        .Col = 5: .SetFocus
              '      End If
              '  End If
          'End With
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

          LabelTotalEquipamento.Caption = "0,00"
          LabelTotalAcessorio.Caption = "0,00"
          LabelTotalFreteSeguro.Caption = "0,00"
          LabelTotalOrcamento.Caption = "0,00"
          With MSHFlexGridOrcamento
                For pContadorLoop = 1 To .Rows - 1
                    .TextMatrix(pContadorLoop, 6) = Format((IIf(Trim(.TextMatrix(pContadorLoop, 4)) = vbNullString, 0, .TextMatrix(pContadorLoop, 4)) _
                                                 * IIf(Trim(.TextMatrix(pContadorLoop, 5)) = vbNullString, 0, .TextMatrix(pContadorLoop, 5))), cMaskCurrency)

                     LabelTotalEquipamento.Caption = Format(CDbl(LabelTotalEquipamento.Caption) + CDbl(.TextMatrix(pContadorLoop, 6)), cMaskCurrency)
                     
                Next
          End With

          With MSHFlexGridAcessorios
                For pContadorLoop = 1 To .Rows - 1
                     If .TextMatrix(pContadorLoop, 1) = vbNullString Then Exit For
                     .TextMatrix(.Row, 6) = Format((IIf(.TextMatrix(.Row, 5) = vbNullString, 0, .TextMatrix(.Row, 5)) _
                                                                   * IIf(.TextMatrix(.Row, 4) = vbNullString, 0, .TextMatrix(.Row, 4))), cMaskCurrency)

                     LabelTotalAcessorio.Caption = Format(CDbl(LabelTotalAcessorio.Caption) + CDbl(.TextMatrix(pContadorLoop, 6)), cMaskCurrency)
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
                       .Clear: .Rows = 2: .Cols = 8: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Código": .ColWidth(1) = 1800: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Descrição": .ColWidth(2) = 6440: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Unid.": .ColWidth(3) = 800: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Qtde": .ColWidth(4) = 900: .ColAlignment(4) = flexAlignRightCenter
                       .Col = 5: .Text = "Vr. Venda": .ColWidth(5) = 1400: .ColAlignment(5) = flexAlignRightCenter
                       .Col = 6: .Text = "Total": .ColWidth(6) = 1400: .ColAlignment(6) = flexAlignRightCenter
                       .Col = 7: .ColWidth(7) = 0
                       .Row = 1: .Col = 2
                   End With

                   With MSHFlexGridAcessorios
                        .Clear: .Rows = 2: .Cols = 8: .Row = 0
                        .Col = 0: .ColWidth(0) = 0
                        .Col = 1: .Text = "Código": .ColWidth(1) = 1900: .ColAlignment(1) = flexAlignLeftCenter
                        .Col = 2: .Text = "Descrição": .ColWidth(2) = 6230: .ColAlignment(2) = flexAlignLeftCenter
                        .Col = 3: .Text = "Unid.": .ColWidth(3) = 900: .ColAlignment(3) = flexAlignLeftCenter
                        .Col = 4: .Text = "Qtde": .ColWidth(4) = 900: .ColAlignment(4) = flexAlignRightBottom
                        .Col = 5: .Text = "Valor": .ColWidth(5) = 1400: .ColAlignment(5) = flexAlignRightBottom
                        .Col = 6: .Text = "Total": .ColWidth(6) = 1400: .ColAlignment(6) = flexAlignRightBottom
                        .Col = 7: .ColWidth(7) = 0
                        .Row = 1: .Col = 2
                    End With
        S_EndOFMessage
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


Private Function FOrcamento(argString As String) As Boolean
          Dim Flag As Boolean

          Let Flag = True

          Select Case argString
                
                 
                 Case "Cliente"
                      If ComboCliente.id = 0 Then
                         S_ErroBox "O Cliente não foi informado.", _
                                   "É necessário informar um cliente para o Pedido.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                  Case "Obra"
                      If comboObra.id = 0 Then
                        S_ErroBox "Não foi informada nenhuma Obra...", _
                                  "É necessário informar uma Obra.", _
                                  "Validação de Campos"
                        Let Flag = False
                      End If
          End Select

          If Not Flag Then
             Select Case argString
                    Case "Cliente": ComboCliente.SetFocus
                    Case "Obra": comboObra.SetFocus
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
                           
                           CnnConexao.Execute "Update Vendas_PedidosVenda " & _
                                               "Set NumeroFatura = Null " & _
                                               ",   DataFatura = Null " & _
                                               ",   FlagFaturaUnificada = False " & _
                                               ",   ID_FaturaUnificada = 0 " & _
                                               "    Where NumeroFatura = '" & txtFatura.Text & "'"

                            MsgBox "Cancelamento de Fatura concluido com sucesso." & vbCrLf & "A Fatura Cancelada será impressa a seguir.", vbExclamation, "Cancelamento!"
                           'MsgBox "Cancelamento de Fatura concluido com sucesso." '& vbCrLf & "A Fatura Cancelada será impressa a seguir.", vbExclamation, "Cancelamento!"
                            
                            Set rstPedidosVendas = CreateObject("ADODB.RecordSet")
                            Set rstPedidosVendas.ActiveConnection = CnnConexao
                            rstPedidosVendas.Open sqlOrcamento, , adOpenKeyset, adCmdTable
                                  
                           'inclui a nota cancelada no arquivo de Notas Canceladas
                           txtAutomatico.Text = LabelCodigo.Caption
                           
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
        
        If MsgBox("Deseja realmente Cancelar este Pedido?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

         S_Message "Excluindo registro..."
                   With rstPedidosVendas
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_PedidoVenda=" & vrtIDOrcamento.Text
                        If Not .EOF Then
                           !Situacao = "CANCELADO"
                           !FlagCancelado = True
                           !LoginExclusao = pUsuarioLogado
                           !DataExclusao = Date
                           !HoraExclusao = time
                           .Update
                           .Requery

                           'Cancelando no financeiro
                            CnnConexao.Execute "Update Financeiro_Financas " & _
                                               "Set FlagCancelado=True " & _
                                               "Where ID_Pedido = " & vrtIDOrcamento.Text

                           S_Message "Marcando para exclusao todos os itens"
                           '       CnnConexao.Execute "Update Vendas_PedidosVendaEquipamento " & _
                           '                          "Set Vendas_PedidosVendaEquipamento.FlagExclusao=False " & _
                           '                          "Where Vendas_PedidosVendaEquipamento.ID_PedidoVenda=" & vrtIDOrcamento.Text
                                                     
                           '       CnnConexao.Execute "Update Vendas_PedidosVendaAcessorios " & _
                           '                          "Set Vendas_PedidosVendaAcessorios.FlagExclusao=False " & _
                           '                          "Where Vendas_PedidosVendaAcessorios.ID_PedidoVenda=" & vrtIDOrcamento.Text

                            
                            MsgBox "Cancelamento concluido com sucesso.", vbExclamation, "Cancelamento!"
                                  
                            txtAutomatico.Text = LabelCodigo.Caption
                         End If
                    End With

GoSToExclude:
             S_EndOFMessage
             Exit Sub

errGoSToExclude:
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

Private Sub SToSearch()
      
       If WhereIm Then
        
                With ToolsSensitiveSearchCadastros
                     If WhereIm And Not WhereAcessorios Then
                            .PassVarWhoParameters = "Vendas_CadastroProdutos|ID_Produto/Codigo/DescricaoResumida|ID_Produto/Código/Descrição|1|2"
                            .PassVarWhoForm = Me.Name
                            .PassVarWhoField = "Equipamento"
                            '.PassVarWhoSql = "SP_ReturnEquipamentos"
                     Else
                           ' .PassVarWhoParameters = "Vendas_PedidosVenda|ID_PedidoVenda/NumeroFatura/Contrato/Cliente|ID_PedidoVenda/Fatura/Contrato/Cliente|1|2"
                            .PassVarWhoForm = Me.Name
                            .PassVarWhoField = "Acessorios"
                           '.PassVarWhoSql = "Pesquisa_Pedidos"
                           
                     End If
                     .Show
                End With
        Else
               With ToolsSensitiveSearchCadastros
                    .PassVarWhoForm = Me.Name
                    .PassVarWhoField = "PedidoVendas"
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
                    pCrystalReport.RecordSelectionFormula = "{Vendas_PedidosVenda.FlagExclusao}=False " & _
                                                            " and {Vendas_PedidosVenda.ID_PedidoVenda} = " & vrtIDOrcamento.Text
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
        If F_MoveRegister(rstPedidosVendas, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_MoveRegister(rstPedidosVendas, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
       If F_MoveRegister(rstPedidosVendas, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_MoveRegister(rstPedidosVendas, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToLoad()
         On Error GoTo errGoSToLoad

         SToNew

         Rem *** CARREGANDO CABEÇA DO ORÇAMENTO ***
         With rstPedidosVendas
                If .RecordCount = 0 Then GoTo GoSToLoad

                S_Message "Cabeça do Orcamento..."
                        mcroundbuttonMenu(26).Visible = False
                        IDObra = !ID_Obra
                        LabelCodigo.Caption = F_Zero(CStr(!ID_PedidoVenda), 5)
                        vrtIDOrcamento.Text = !ID_PedidoVenda
                        IDOrcamento = !ID_PedidoVenda
                        ComboCliente.id = !id_cliente
                        ComboVendedor.id = IIf(IsNull(!ID_Vendedor), 0, !ID_Vendedor)
                        txtEndereço.Text = IIf(IsNull(ComboCliente.Column(3)), vbNullString, ComboCliente.Column(3))
                        txtBairro.Text = IIf(IsNull(ComboCliente.Column(4)), vbNullString, ComboCliente.Column(4))
                        txtCidade.Text = IIf(IsNull(ComboCliente.Column(5)), vbNullString, ComboCliente.Column(5))
                        txtEstado.Text = IIf(IsNull(ComboCliente.Column(6)), vbNullString, ComboCliente.Column(6))
                        comboObra.id = !ID_Obra
                        txtDataFatura.Text = IIf(IsNull(!DataFatura), vbNullString, !DataFatura)
                        txtFatura.Text = IIf(IsNull(!NumeroFatura), vbNullString, !NumeroFatura)
                        txtNotaFiscal.Text = IIf(IsNull(!NotaFiscal), vbNullString, !NotaFiscal)
                        txtDataNotaFiscal.Text = IIf(IsNull(!DataNota), vbNullString, !DataNota)
                        txtCondicoesPagamento.Text = IIf(IsNull(!CondicoesPagamento), vbNullString, !CondicoesPagamento)
                        ComboTransportadora.id = !ID_Transportadora
                        ComboVendedor.id = !ID_Vendedor
                        ComboSubGrupo.id = IIf(IsNull(!ID_SubGrupo), vbNullString, !ID_SubGrupo)
                        ComboBanco.id = IIf(IsNull(!ID_Banco), vbNullString, !ID_Banco)
                        ComboNaturezaOperacao.id = IIf(IsNull(!ID_NaturezaOperação), vbNullString, !ID_NaturezaOperação)
                        txtObservação.Text = IIf(IsNull(!Observacao), vbNullString, !Observacao)
                        If Not IsNull(!Elaborado) Then vrtElaborado.Text = !Elaborado
                        If Not IsNull(!TotalEquipamento) Then LabelTotalEquipamento.Caption = Format(!TotalEquipamento, cMaskCurrency)
                        If Not IsNull(!TotalAcessorios) Then LabelTotalAcessorio.Caption = Format(!TotalAcessorios, cMaskCurrency)
                        If Not IsNull(!ValorDesconto) Then LabelTotalDesconto.Caption = Format(!ValorDesconto, cMaskCurrency)
                        If Not IsNull(!ValorDesconto) Then txtValorDesconto.Text = Format(!ValorDesconto, cMaskCurrency)
                        If Not IsNull(!TotalOrcamento) Then LabelTotalOrcamento.Caption = Format(!TotalOrcamento, cMaskCurrency)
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
                        FrameFatura.Caption = "Fatura"
                     
                        If txtFatura.Text <> vbNullString Then
                           mcroundbuttonMenu(13).Enabled = False
                        Else
                           mcroundbuttonMenu(13).Enabled = True
                        End If
                        
         End With

         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command
         
         SGradeTitulo
         
         Set cmdEquipamentos.ActiveConnection = CnnConexao
             cmdEquipamentos.CommandText = "SPVendas_ReturnPedidosVendasEquipamentos"
         Set rstEquipamentos = cmdEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   
                   Do While Not .EOF
                       If !ID_Equipamento > 0 Then
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 0) = !ID_Equipamento
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 3) = IIf(IsNull(!UnidadeMedida), vbNullString, !UnidadeMedida)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 4) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 5) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 6) = Format(IIf(IsNull(!Total), 0, !Total), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 7) = IIf(IsNull(!ID_PedidoVendaEquipamento), vbNullString, !ID_PedidoVendaEquipamento)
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
         
         Rem *******************************************

         Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
         Dim rstAcessorios As New ADODB.Recordset
         Dim cmdAcessorios As New ADODB.Command
         
         Set cmdAcessorios.ActiveConnection = CnnConexao
             cmdAcessorios.CommandText = "SPVendas_ReturnPedidosVendasAcessorios"
         Set rstAcessorios = cmdAcessorios.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstAcessorios
             ' SGradeac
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
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 6) = Format(IIf(IsNull(!Total), 0, !Total), cMaskCurrency)
                                MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 7) = IIf(IsNull(!ID_PedidoVenda), 0, !ID_PedidoVenda)
                                MSHFlexGridAcessorios.AddItem vbNullString
                           End If
                          .MoveNext
                 Loop
              End If
              .Close
              Set rstAcessorios = Nothing
              Set cmdAcessorios = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridAcessorios

         SCalculoTotalNaGrade
         
         Rem *** CARREGANDO DADOS DA FATURA ***
         Dim rstFaturas As New ADODB.Recordset
         Dim cmdFaturas As New ADODB.Command
         
        
        Set cmdFaturas.ActiveConnection = CnnConexao
            cmdFaturas.CommandText = "SPVendas_ReturnPedidosVendasFaturas"
        Set rstFaturas = cmdFaturas.Execute(, Array(EmpresaID, vrtIDOrcamento.Text), adCmdStoredProc)

        With rstFaturas
             SGradeCondicoesPagamento
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                         MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 0) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                         MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                         If Not IsNull(!DataVencimento) Then MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 2) = IIf(IsNull(!DataVencimento), vbNullString, F_Week(!DataVencimento, IniToShowExtenseDate))
                         MSHFlexGridPagamento.AddItem vbNullString
                
                         .MoveNext
                Loop
             End If
             .Close
             Set rstAcessorios = Nothing
             Set cmdAcessorios = Nothing
        End With
        ComboCliente.SetFocus

GoSToLoad:
         S_EndOFMessage
         Exit Sub

errGoSToLoad:
   Select Case F_Err(Err.Number, "SToLoad", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub
Private Sub SToSave(Silent As Boolean)
        On Error GoTo errGoSToSave
        Dim DataExpirar As Date
        
        Dim CountDetalhes As Integer
        Dim xContaDetalhe As Integer
        Dim IncluirFatura As String
        Dim TotalReposicao As Double
        
        S_Message "Consistencia dos dados..."
                 If Not FOrcamento("Cliente") Then GoTo GoSToSave
                 If Not FOrcamento("Obra") Then GoTo GoSToSave
                 If Not FOrcamento("Estoque") Then GoTo GoSToSave
                 If Not FOrcamento("NF") Then GoTo GoSToSave
                 If Not FOrcamento("Contrato") Then GoTo GoSToSave
                 'Verifica se o cliente está bloqueado
                 SVerificaClienteBloqueado
                 
                 SCalculoTotalNaGrade
                 
                 DataExpirar = DateAdd("d", 5, DataDemo)
                 
                 If Format(DataExpirar, "yyyy/mm/dd") < Format(ActDataEntrega.Text, "yyyy/mm/dd") Then
                          MsgBox "Erro ao abrir arquivo de Pedidos. Chame o suporte tecnico.", vbExclamation + vbOKOnly, "Consistencia de Dados"
                          Exit Sub
                 End If

        S_Message "Gravando"
                  With rstPedidosVendas
                       If Trim(vrtIDOrcamento.Text) = vbNullString Then
                          .AddNew
                       Else
                          .Find "ID_PedidoVenda=" & vrtIDOrcamento.Text
                          If Not .EOF Then
                             If Not Silent Then
                                    If MsgBox("Pedido já Cadastrado!" & vbCrLf & _
                                       "Deseja realmente ALTERAR ?", _
                                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                       "Pedido de Alteração.") = vbNo Then GoTo GoSToSave
                                    End If
                              End If
                           End If
                           

                           Rem *** GRAVANDO CABEÇA DO ORÇAMENTO ***
                           !ID_Empresa = EmpresaID
                           !id_cliente = ComboCliente.id
                           !ID_Obra = comboObra.id
                           !Elaborado = pUsuarioLogado
                           !CondicoesPagamento = txtCondicoesPagamento.Text
                           !ID_Banco = ComboBanco.id
                           !ID_Vendedor = ComboVendedor.id
                           !Observacao = IIf(Trim(txtObservação.Text) = vbNullString, Null, txtObservação.Text)
                           !CondicoesPagamento = IIf(Trim(txtCondicoesPagamento.Text) = vbNullString, Null, txtCondicoesPagamento.Text)
                           !TotalEquipamento = CDbl(IIf(Trim(LabelTotalEquipamento.Caption) = vbNullString, "0", LabelTotalEquipamento.Caption))
                           !TotalAcessorios = CDbl(IIf(Trim(LabelTotalAcessorio.Caption) = vbNullString, "0", LabelTotalAcessorio.Caption))
                           !TotalOrcamento = CDbl(IIf(Trim(LabelTotalOrcamento.Caption) = vbNullString, "0", LabelTotalOrcamento.Caption))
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
                           Let IDOrcamento = !ID_PedidoVenda
                           vrtIDOrcamento.Text = !ID_PedidoVenda
                       'End If
                     End With

                     Rem *** ITEM DO ORÇAMENTO **************************
                     
                       Dim AxContrato As String
                       S_Message "Gravando os detalhes do Pedido"
                                With MSHFlexGridOrcamento
                                     For CountDetalhes = 1 To .Rows - 1
                                         
                                         If Trim(.TextMatrix(CountDetalhes, 7)) <> vbNullString Then
                                             If .TextMatrix(CountDetalhes, 0) <> "" Then
                                                    rstPedidosVendasEquipamentos.MoveFirst
                                                    rstPedidosVendasEquipamentos.Find "ID_PedidoVendaEquipamento = " & .TextMatrix(CountDetalhes, 7)
                                                    If Not rstPedidosVendasEquipamentos.EOF Then
                                                         rstPedidosVendasEquipamentos!ID_PedidoVenda = IDOrcamento
                                                         rstPedidosVendasEquipamentos!ID_Equipamento = .TextMatrix(CountDetalhes, 0)
                                                         rstPedidosVendasEquipamentos!Codigo = .TextMatrix(CountDetalhes, 1)
                                                         rstPedidosVendasEquipamentos!Descricao = IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2))
                                                         rstPedidosVendasEquipamentos!UnidadeMedida = IIf(Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString, Null, .TextMatrix(CountDetalhes, 3))
                                                         rstPedidosVendasEquipamentos!quantidade = .TextMatrix(CountDetalhes, 4)
                                                         rstPedidosVendasEquipamentos!Valor = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 5)) = vbNullString, "0", .TextMatrix(CountDetalhes, 5)))
                                                         rstPedidosVendasEquipamentos!Total = CDbl(.TextMatrix(CountDetalhes, 6))
                                                         rstPedidosVendasEquipamentos.Update
                                                    End If
                                               End If
                                             
                                         Else
                                         
                                                If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                                     rstPedidosVendasEquipamentos.AddNew
                                                     rstPedidosVendasEquipamentos!ID_Empresa = EmpresaID
                                                     rstPedidosVendasEquipamentos!ID_PedidoVenda = IDOrcamento
                                                     rstPedidosVendasEquipamentos!ID_Equipamento = .TextMatrix(CountDetalhes, 0)
                                                     rstPedidosVendasEquipamentos!Codigo = .TextMatrix(CountDetalhes, 1)
                                                     rstPedidosVendasEquipamentos!Descricao = IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2))
                                                     rstPedidosVendasEquipamentos!UnidadeMedida = IIf(Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString, Null, .TextMatrix(CountDetalhes, 3))
                                                     rstPedidosVendasEquipamentos!quantidade = .TextMatrix(CountDetalhes, 4)
                                                     rstPedidosVendasEquipamentos!Valor = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 5)) = vbNullString, "0", .TextMatrix(CountDetalhes, 5)))
                                                     rstPedidosVendasEquipamentos!Total = CDbl(.TextMatrix(CountDetalhes, 6))
                                                     If IsNull(rstPedidosVendasEquipamentos!DataCadastro) Then rstPedidosVendasEquipamentos!DataCadastro = Date
                                                     rstPedidosVendasEquipamentos.Update
                                               End If
                                                    
                                                     
                                         End If
                                       Next
                                 End With

                        Rem *** ITEM - ACESSORIOS **************************
                        S_Message "Marcando para exclusao todos os itens"
                                  CnnConexao.Execute "Delete * from Vendas_PedidosVendasAcessorios " & _
                                                     "Where Vendas_PedidosVendasAcessorios.ID_PedidoVenda=" & IDOrcamento

                        S_Message "Gravando os detalhes do Pedido"
                                  Dim ValorReposicao As Double
                                  With MSHFlexGridAcessorios
                                       For CountDetalhes = 1 To .Rows - 1
                                           If Trim(.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
                                              rstPedidosVendasAcessorios.AddNew
                                              rstPedidosVendasAcessorios!ID_Empresa = EmpresaID
                                              rstPedidosVendasAcessorios!ID_PedidoVenda = IDOrcamento
                                              rstPedidosVendasAcessorios!ID_Acessorio = .TextMatrix(CountDetalhes, 0)
                                              rstPedidosVendasAcessorios!Codigo = IIf(Trim(.TextMatrix(CountDetalhes, 1)) = vbNullString, vbNullString, .TextMatrix(CountDetalhes, 1))
                                              rstPedidosVendasAcessorios!Descricao = IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2))
                                              rstPedidosVendasAcessorios!Unidade = IIf(Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString, Null, .TextMatrix(CountDetalhes, 3))
                                              rstPedidosVendasAcessorios!quantidade = .TextMatrix(CountDetalhes, 4)
                                              rstPedidosVendasAcessorios!Valor = CDbl(.TextMatrix(CountDetalhes, 5))
                                              rstPedidosVendasAcessorios!Total = CDbl(.TextMatrix(CountDetalhes, 6))
                                              If IsNull(rstPedidosVendasAcessorios!DataCadastro) Then rstPedidosVendasAcessorios!DataCadastro = Date
                                              rstPedidosVendasAcessorios.Update
                                           End If
                                        Next
                                  End With
                         Rem ***********************************************

                         'grava os dados da Fatura
                         CnnConexao.Execute "Delete * from Vendas_PedidosVendasFaturas " & _
                                            "Where ID_PedidoVenda = " & vrtIDOrcamento.Text
                                           
                         For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
                                If MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) <> vbNullString Then
                                   Let IncluirFatura = "Insert Into Vendas_PedidosVendasFaturas (ID_Empresa, ID_PedidoVenda, DataVencimento, Valor, DataCadastro) " & _
                                                     "Values " & _
                                                     "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) & "', " & Replace(Replace(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0), ".", ""), ",", ".") & ",'" & Date & "')"
                                   CnnConexao.Execute (IncluirFatura)
                                End If
                         Next
                         
                       
                         If Not Silent Then MsgBox "Pedido de Venda Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                         rstPedidosVendas.Close
                         Set rstPedidosVendas = Nothing
               
                         Set rstPedidosVendas = CreateObject("ADODB.RecordSet")
                         Set rstPedidosVendas.ActiveConnection = CnnConexao
                         rstPedidosVendas.Open sqlOrcamento, , adOpenKeyset, adCmdTable
                         txtAutomatico.Text = vrtIDOrcamento.Text

                        
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
   Select Case F_Err(Err.Number, "SToSave", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub

Private Sub SToNew()
       
        On Error GoTo errGoSToNew

        Dim Controles As Control
        
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.id = 0
        Next
        IDFaturaUnificada = 0
        txtValorDesconto.Text = 0
        txtValorFrete.Text = 0
        txtValorSeguro.Text = 0
        ComboNaturezaOperacao.id = 1
        GerouFatura = False
        LabelOrcamento(8).Caption = Date
        LabelCodigo.Caption = "00"
        LabelTotalEquipamento.Caption = "0,00"
        LabelTotalAcessorio.Caption = "0,00"
        LabelTotalFreteSeguro.Caption = "0,00"
        LabelTotalOrcamento.Caption = "0,00"
        mcroundbuttonMenu(26).Visible = False
     
        mcroundbuttonMenu(13).Enabled = True

        SGradeTitulo
        SGradeCondicoesPagamento

        ComboCliente.SetFocus
        S_EndOFMessage
        Exit Sub

errGoSToNew:
   Select Case F_Err(Err.Number, "SToNew", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub



Private Sub MSHFlexGridOrcamento_DblClick()
        On Error GoTo ErrorDblClick
        
        Dim xExcluir As String
        If MSHFlexGridOrcamento.CellForeColor <> vbRed Then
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
             If MsgBox(xExcluir & vbCrLf & vbCrLf & "Deseja Realmente EXCLUIR este Equipamento da Grade?" & vbCrLf & vbCrLf, vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridOrcamento
             If IDOrcamento = 0 Then
                    Dim CountDetalhes As Integer
                    With MSHFlexGridOrcamento
                         For CountDetalhes = 1 To .Cols - 1
                             .TextMatrix(.Row, CountDetalhes) = vbNullString
                         Next
                    End With
             End If
             If .Row > 0 Then
                   CnnConexao.Execute "Delete from Vendas_PedidosVendasEquipamentos where ID_PedidoVendaEquipamento = " & .TextMatrix(.Row, 7)
                   .RemoveItem .Row
                   .AddItem vbNullString
             End If
            SCalculoTotalNaGrade
               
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
                                           Dim rstEquipamento As New ADODB.Recordset
                                           Dim cmdEquipamento As New ADODB.Command
                                           
                                           Set cmdEquipamento.ActiveConnection = CnnConexao
                                               cmdEquipamento.CommandText = "SPVendas_ReturnEquipamentoOrcamento"
                                           Set rstEquipamento = cmdEquipamento.Execute(, Array(.TextMatrix(.Row, .Col), EmpresaID), adCmdStoredProc)
                                           If rstEquipamento.RecordCount > 0 Then
                                              .TextMatrix(.Row, 0) = rstEquipamento!ID_Produto
                                              .TextMatrix(.Row, 2) = IIf(IsNull(rstEquipamento!Descricao), vbNullString, rstEquipamento!Descricao)
                                              .TextMatrix(.Row, 3) = IIf(IsNull(rstEquipamento!UnidadeMedia), vbNullString, rstEquipamento!UnidadeMedia)
                                              .TextMatrix(.Row, 4) = 1
                                              .Col = 3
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
                                        .Col = 3
                                        
                                    Case 2 'Descricao
                                           .Col = 5
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 3 'Unidade
                                          .Col = 4
                                   
                                    Case 4 'Quantidade
                                           If Trim(.Text) = vbNullString Then .Text = 1
                                           If Trim(.Text) = vbNullString Then
                                              S_ErroBox "Não foi informado a quantidade Vendida.", _
                                                        "Informe quantidade Vendida.", _
                                                        "Validações de Campos"
                                              .Col = 4: .SetFocus
                                           Else
                                              .Col = 5
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           End If
                                    
                                    Case 5 'Valor
                                           If Trim(.Text) = "" Then
                                              S_ErroBox "Não foi informado o valor para o Equipamento.", _
                                                        "Informe o valor para este Equipamento.", _
                                                        "Validação de Campos"
                                              Let FlagEquipamentoValor = True
                                              .Col = 5:  .SetFocus
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                            Else
                                               .Text = Format(.Text, cMaskCurrency)
                                               .TextMatrix(.Row, 6) = Format(.TextMatrix(.Row, 4) * .TextMatrix(.Row, 5), cMaskCurrency)
                                                                 
                                               .Col = 6:  .SetFocus
                                               S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                            End If
                                 
                                    Case 6 'Total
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
                                If .Col = 1 Then
                                   If .Col = 1 And MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 14) <> vbNullString Then
                                                   S_ErroBox "O Equipamento não pode ser alterado depois do Pedido gravado." & vbCrLf & _
                                                             "Se deseja alterar o Equipamento, exclua-o no pedido lance o que deseja.", _
                                                             "Excluir a linha com o Equipamento.", _
                                                             "Validação de Campo..."
                                                  .Col = 1: .SetFocus
                                                  Exit Sub
                                   End If

                                  
                                   If Trim(.Text) <> vbNullString Then
                                      S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                      .Text = Left(.Text, Len(.Text) - 1)
                                   End If
                                End If
                                If .Col = 4 Or .Col = 5 Or .Col = 6 Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                   .Text = vbNullString
                                End If
                           Case 44
                                If .Col = 1 Or .Col = 4 Or .Col = 5 Or .Col = 6 Then .Text = .Text + Chr(KeyAscii)
                           Case Else
                                If .Col = 1 Or .Col = 3 Then
                                   .Text = .Text + Chr(KeyAscii)
                                Else
                                   If .Col = 4 Or .Col = 5 Or .Col = 6 Then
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
                      With rstPedidosVendas
                           If .RecordCount > 0 Then .MoveFirst
                              .Find "ID_PedidoVenda=" & txtAutomatico.Text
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
        If KeyAscii = vbKeyReturn Then txtObservacaoFatura.SetFocus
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
            SCondicaoDePagamento
            ComboSubGrupo.SetFocus
         End If
End Sub

Private Sub txtCondicoesPagamento_LostFocus()
         txtCondicoesPagamento.BackColor = IniColorLostFocus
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
              If txtValorDesconto.Text = vbNullString Then txtValorDesconto.Text = "0,00"
              txtValorDesconto.Text = Format(txtValorDesconto.Text, cMaskCurrency)
              LabelTotalDesconto.Caption = txtValorDesconto.Text
              SCalculoTotalNaGrade
            
          ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
          End If
End Sub

Private Sub txtValorDesconto_LostFocus()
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
        If KeyAscii = vbKeyReturn Then SToSave False
End Sub

Private Sub txtLocalEntrega_LostFocus()
        txtLocalEntrega.BackColor = IniColorLostFocus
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
         If KeyAscii = vbKeyReturn Then
              With MSHFlexGridOrcamento
                   .Col = 1
                   .Row = 1
                   .SetFocus
              End With
        End If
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
        If KeyAscii = vbKeyReturn Then txtLocalEntrega.SetFocus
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
           txtCondicoesPagamento.Text = IIf(IsNull(ComboCliente.Column(7)), vbNullString, ComboCliente.Column(7))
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
                  Let VersaoWin = "Pedidos de Vendas."
                  Me.Left = (HBSLoc.Width - Me.Width) / 2
                  Me.Top = 60
                  Me.Caption = VersaoWin
                  S_BackColor Me
                  Show
                  vrtElaborado.BackColor = RGB(192, 223, 239)
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_PedidosVendas") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Vendas_PedidosVendasEquipamentos") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Vendas_PedidosVendasAcessorios") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Cadastro_Clientes") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Vendas_CadastroObras") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let sqlOrcamento = "Select * From Vendas_PedidosVendas " & _
                                     "Where FlagExclusao=False " & _
                                     "order by ID_PedidoVenda"

                  Let sqlOrcamentoEquipamento = "Select * From Vendas_PedidosVendasEquipamentos " & _
                                                "Where Vendas_PedidosVendasEquipamentos.FlagExclusao=False "
                                                
                  Let sqlOrcamentoAcessorio = "Select * From Vendas_PedidosVendasAcessorios " & _
                                              "Where Vendas_PedidosVendasAcessorios.FlagExclusao=False"

        S_Message "Abrindo o arquivo de Pedidos..."
                  Set rstPedidosVendas = CreateObject("ADODB.RecordSet")
                  Set rstPedidosVendas.ActiveConnection = CnnConexao
                  rstPedidosVendas.Open sqlOrcamento, , adOpenKeyset, adCmdTable

        S_Message "Abrindo o arquivo de Pedidos Equipamentos..."
                  Set rstPedidosVendasEquipamentos = CreateObject("ADODB.RecordSet")
                  Set rstPedidosVendasEquipamentos.ActiveConnection = CnnConexao
                  rstPedidosVendasEquipamentos.Open sqlOrcamentoEquipamento, , adOpenKeyset, adCmdTable

        S_Message "Abrindo o arquivo de Pedidos Acessorios..."
                  Set rstPedidosVendasAcessorios = CreateObject("ADODB.RecordSet")
                  Set rstPedidosVendasAcessorios.ActiveConnection = CnnConexao
                  rstPedidosVendasAcessorios.Open sqlOrcamentoAcessorio, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  S_ShotCutKeyBaseboard rstPedidosVendas.AbsolutePosition, rstPedidosVendas.RecordCount, Me
                  SGradeTitulo
                  
        S_Message "Carregar combos"
                  SCombos
                  SToNew
                  
        S_Message "Posicionamento de registro..."
                  SPosicionamento

                  ComboCliente.SetFocus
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

        rstPedidosVendas.Close
        Set rstPedidosVendas = Nothing
        rstPedidosVendasEquipamentos.Close
        Set rstPedidosVendasEquipamentos = Nothing
        rstPedidosVendasAcessorios.Close
        Set rstPedidosVendasAcessorios = Nothing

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
        
        If rstPedidosVendas!FlagFaturaUnificada Then
                    Dim sqlFaturasUnificadas As String
                    Dim rstFaturasUnificadas As New ADODB.Recordset

                    Let sqlFaturasUnificadas = "Select * From Vendas_PedidosVendaFaturasUnificadas " & _
                                      "Where (((Vendas_PedidosVendaFaturasUnificadas.FlagExclusao)=False) and ((Vendas_PedidosVendaFaturasUnificadas.ID_Empresa)=" & EmpresaID & ")) " & _
                                      "order by ID_PedidoVendaFaturaUnificada"


                    Set rstFaturasUnificadas = CreateObject("ADODB.RecordSet")
                    Set rstFaturasUnificadas.ActiveConnection = CnnConexao
                    rstFaturasUnificadas.Open sqlFaturasUnificadas, , adOpenKeyset, adCmdTable
                   
                     rstFaturasUnificadas.Find "ID_PedidoVendaFaturaUnificada = " & rstPedidosVendas!ID_FaturaUnificada
                     If Not rstPedidosVendas.EOF Then
            
                                    S_Message "Carregando View do Relatório..."
                                    'Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificada.rpt")
                                    
                                    
                                    
                                    Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(rstPedidosVendas!Situacao = "CANCELADO", "rptFaturaUnificadaCancelada.rpt", "rptFaturaUnificada.rpt"))
                                    
                                    Set pCrystalDatabase = pCrystalReport.DataBase
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview
            
                                    S_Message "Verificando localização da base de dados..."
                                    
                                    Set pCrystalSubReport = pCrystalReport.OpenSubreport("Contratos")
                                    For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next

                                    For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next
            
                                    'pCrystalReport.RecordSelectionFormula = "{Vendas_PedidosVendaFaturasUnificadas.FlagExclusao}=False " & _
                                    '                                        " and {Vendas_PedidosVendaFaturasUnificadas.ID_PedidoVendaFaturaUnificada} = " & rstPedidosVendas!ID_FaturaUnificada
                                                                           
                                                                           
                                    pCrystalReport.RecordSelectionFormula = "{Vendas_PedidosVendaFaturasUnificadas.FlagExclusao}=False " & _
                                                                " and {Vendas_PedidosVendaFaturasUnificadas.ID_PedidoVendaFaturaUnificada} = " & rstPedidosVendas!ID_FaturaUnificada & _
                                                                " and {Vendas_PedidosVendaFaturasUnificadasEquipamentos.ID_PedidoVendaFaturaUnificada} = " & rstPedidosVendas!ID_FaturaUnificada
                                                                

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
                                                                   "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !UnidadeMedida & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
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
                   
                     If rstPedidosVendas.RecordCount > 0 Then rstPedidosVendas.MoveFirst
                     rstPedidosVendas.Find "ID_PedidoVenda = " & vrtIDOrcamento.Text
                     If Not rstPedidosVendas.EOF Then
                                    
            
                                    S_Message "Carregando View do Relatório..."
                                     If axDescricaoUnicaFatura Then
                                        If rstPedidosVendas!FlagTipoFatura = "1" Then
                                           Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaPedidoVendaDescricaoUnica.rpt")
                                        Else
                                           Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rprReciboFatura.rpt")
                                        End If
                                    Else
                                       Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(rstPedidosVendas!Situacao = "CANCELADO", "rptFaturaCancelada.rpt", "rptFatura.rpt"))
                                    End If
                                    Set pCrystalDatabase = pCrystalReport.DataBase
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview
            
                                    S_Message "Verificando localização da base de dados..."
                                    For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next
            
                                    pCrystalReport.RecordSelectionFormula = "{Vendas_PedidosVendas.FlagExclusao}=False " & _
                                                                            " and {Vendas_PedidosVendas.ID_PedidoVenda} = " & vrtIDOrcamento.Text
                                    '                                        " and {Vendas_PedidosVendaFaturas.ID_PedidoVenda} = " & vrtIDOrcamento.Text
                                                                           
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

                    Let sqlFaturasUnificadas = "Select * From Vendas_PedidosVendaFaturasUnificadas " & _
                                      "Where (((Vendas_PedidosVendaFaturasUnificadas.FlagExclusao)=False) and ((Vendas_PedidosVendaFaturasUnificadas.ID_Empresa)=" & EmpresaID & ")) " & _
                                      "order by ID_PedidoVendaFaturaUnificada"


                    Set rstFaturasUnificadas = CreateObject("ADODB.RecordSet")
                    Set rstFaturasUnificadas.ActiveConnection = CnnConexao
                    rstFaturasUnificadas.Open sqlFaturasUnificadas, , adOpenKeyset, adCmdTable
                   
                     rstFaturasUnificadas.Find "ID_PedidoVendaFaturaUnificada = " & IDFaturaUnificadaCancelada
                     If Not rstPedidosVendas.EOF Then
            
                                    S_Message "Carregando View do Relatório..."
                                    Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificadaCancelada.rpt")
            
                                    Set pCrystalDatabase = pCrystalReport.DataBase
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview
            
                                    S_Message "Verificando localização da base de dados..."
                                    
                                   ' Set pCrystalSubReport = pCrystalReport.OpenSubreport("Contratos")
                                   ' For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                                   '     pCrystalDatabaseTable.Location = IniPathDataBase
                                   ' Next

                                    For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next
            
                                    pCrystalReport.RecordSelectionFormula = "{Vendas_PedidosVendaFaturasUnificadas.FlagExclusao}=False " & _
                                                                " and {Vendas_PedidosVendaFaturasUnificadas.ID_PedidoVendaFaturaUnificada} = " & IDFaturaUnificadaCancelada & _
                                                                " and {Vendas_PedidosVendaFaturasUnificadasEquipamentos.ID_PedidoVendaFaturaUnificada} = " & IDFaturaUnificadaCancelada
                                    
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
                                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_PedidoVenda, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !UnidadeMedida & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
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
                                            CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_PedidoVenda, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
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
                   
                     If rstPedidosVendas.RecordCount > 0 Then rstPedidosVendas.MoveFirst
                     rstPedidosVendas.Find "ID_PedidoVenda = " & vrtIDOrcamento.Text
                     If Not rstPedidosVendas.EOF Then
                                    
            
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
            
                                    pCrystalReport.RecordSelectionFormula = "{Vendas_PedidosVenda.FlagExclusao}=False " & _
                                                                            " and {Vendas_PedidosVenda.ID_PedidoVenda} = " & vrtIDOrcamento.Text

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
        If Len(Trim(txtFatura.Text)) > 0 Then
            S_ErroBox "Este contrato já gerou fatura. Não pode gerar mais de uma fatura.", _
                     "Fatura Gerada.", _
                     "Validação de Campo..."
            Exit Sub
        End If

        MSGAlerta.titulo = "Gerar Fatura"
        MSGAlerta.Mensagem = "Preparando Dados para Impressão. Aguarde!"
        MSGAlerta.Show
        DoEvents
        
        'salva as informações da fatura
        SToSave True
        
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
                            CnnConexao.Execute "Update Vendas_PedidosVendas Set " & _
                                               "NumeroFatura = '" & IIf(IsNull(axUltimaFatura), vbNullString, axUltimaFatura) & "', " & _
                                               "DataFatura = '" & Date & "', " & _
                                               "VencimentoFatura = '" & MSHFlexGridPagamento.TextMatrix(1, 1) & "' " & _
                                               "Where ID_PedidoVenda = " & vrtIDOrcamento.Text
                     End If

                      Let sqlOrcamento = "Select * From Vendas_PedidosVendas " & _
                                         "Where (((Vendas_PedidosVendas.FlagExclusao)=False) and ((Vendas_PedidosVendas.ID_Empresa)=" & EmpresaID & ")) " & _
                                         "order by ID_PedidoVenda"
                                         
                      Set rstPedidosVendas = CreateObject("ADODB.RecordSet")
                      Set rstPedidosVendas.ActiveConnection = CnnConexao
                      rstPedidosVendas.Open sqlOrcamento, , adOpenKeyset, adCmdTable
                      
                   End If
             End With
             txtFatura.Text = axUltimaFatura
             txtDataFatura.Text = Date
        End If
        
        GerouFatura = True
        
        'carregar os equipamentos e acessorios num só arquivo
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        'CnnConexao.Execute "Delete * from Temp_Relatorio where ID_PedidoVenda = " & vrtIDOrcamento.Text
         
         
        
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstTempEquipamentos As New ADODB.Recordset
         Dim cmdTempEquipamentos As New ADODB.Command
         
         Set cmdTempEquipamentos.ActiveConnection = CnnConexao
             cmdTempEquipamentos.CommandText = "SPVendas_ReturnPedidosVendasEquipamentos"
         Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstTempEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                             If !Codigo <> vbNullString Then
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                "Values " & _
                                                "(" & EmpresaID & ", " & vrtIDOrcamento.Text & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !UnidadeMedida & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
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
             cmdTempAcessorios.CommandText = "SPVendas_ReturnPedidosVendasAcessorios"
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
        
        CnnConexao.CommitTrans
        
        S_Message "Ativando Impressão de Fatura..."
       On Error GoTo ErrorReport
       
       If rstPedidosVendas.RecordCount > 0 Then rstPedidosVendas.MoveFirst
       rstPedidosVendas.Find "ID_PedidoVenda = " & vrtIDOrcamento.Text
       If Not rstPedidosVendas.EOF Then
                        Dim CountTable As Long
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing


                        S_Message "Carregando View do Relatório..."
                        
                        If axDescricaoUnicaFatura Then
                             If Trim(TipoGerarFatura) = "1" Then
                                 Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaPedidoVendaDescricaoUnica.rpt")
                             Else
                                 Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rprReciboPedidoVendaFatura.rpt")
                             End If
                        Else
                             Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFatura.rpt")
                        End If

                        Set pCrystalDatabase = pCrystalReport.DataBase
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next

                        pCrystalReport.RecordSelectionFormula = "{Vendas_PedidosVendas.FlagExclusao}=False " & _
                                                                " and {Vendas_PedidosVendas.ID_PedidoVenda} = " & vrtIDOrcamento.Text
                        '                                       " and {Vendas_PedidosVendaFaturas.ID_PedidoVenda} = " & vrtIDOrcamento.Text
                                                               
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing

      Else
              S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      rstPedidosVendas.Close
      Set rstPedidosVendas = Nothing
      Set rstPedidosVendas = CreateObject("ADODB.RecordSet")
      Set rstPedidosVendas.ActiveConnection = CnnConexao
      rstPedidosVendas.Open sqlOrcamento, , adOpenKeyset, adCmdTable
               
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
Private Sub SAcessorios(ArgID As Long)
        Dim rstAcessorios As New ADODB.Recordset
        Dim cmdAcessorios As New ADODB.Command
        
        Set cmdAcessorios.ActiveConnection = CnnConexao
            cmdAcessorios.CommandText = "SPReturn_ProdutosAcessorios"
        Set rstAcessorios = cmdAcessorios.Execute(, ArgID, adCmdStoredProc)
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
               Set cmdAcessorios = Nothing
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
                                    !ID_Estabelecimento = ComboCliente.id
                                    !ID_TipoDocumento = 9
                                    !Documento = IIf(axUltimaFatura = 0, Null, axUltimaFatura)
                                    !NotaFiscal = IIf(axUltimaFatura = 0, Null, axUltimaFatura)
                                    !Tipo = IIf(TipoGerarFatura = vbNullString, "1", Trim(TipoGerarFatura))
                                    !ID_SubGrupo = ComboSubGrupo.id
                                    !Valor = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0) = vbNullString, 0, CDbl(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)))
                                    !DataPrevisao = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
                                    !DataVencimento = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
                                    !DataPagamento = Null
                                    !ID_Banco = ComboBanco.id
                                    !ValorPago = 0
                                    !ID_Pedido = vrtIDOrcamento.Text
                                    !FlagOperacao = True
                                    !FlagStatus = False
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
                txtValorDesconto.SetFocus
         End If
End Sub

Private Sub txtValorSeguro_LostFocus()
        txtValorSeguro.BackColor = IniColorLostFocus
        If Len(Trim(txtValorSeguro.Text)) = 0 Then txtValorSeguro.Text = 0
        SCalculoTotalNaGrade
End Sub


Private Sub SCadastroCliente()
        Dim rstCadastroCliente As New ADODB.Recordset
        Dim IDAdicaoCliente As Integer
        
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
                      !id_cliente = ComboCliente.id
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
                            With rstPedidosVendas
                                 If .RecordCount > 0 Then .MoveFirst
                                    .Find "ID_PedidoVenda=" & vrtIDOrcamento.Text
                                    If Not .EOF Then SToLoad
                            End With
                      End If
                    End If

        S_EndOFMessage
End Sub

Private Sub SCondicaoDePagamento()
          Dim NovoValor As Currency
          Dim CountVezes As Integer
          
          
          If Len(Trim(txtCondicoesPagamento.Text)) = 0 Then txtCondicoesPagamento.Text = 0
          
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
                      ADataE = Date + (aDiaFatura(CountVezes))
                     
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













