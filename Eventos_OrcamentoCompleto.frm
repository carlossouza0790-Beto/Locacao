VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Orcamento_EquipamentosCompleto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Orçamento Completo"
   ClientHeight    =   8235
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   17550
   Icon            =   "Eventos_OrcamentoCompleto.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8235
   ScaleWidth      =   17550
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
      Height          =   4935
      Left            =   3720
      TabIndex        =   0
      Top             =   8990
      Visible         =   0   'False
      Width           =   10815
      Begin VB.TextBox txtEstadoCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   2
         TabIndex        =   12
         ToolTipText     =   "Informe o Estado do Cliente"
         Top             =   2640
         Width           =   735
      End
      Begin VB.TextBox txtCidadeCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   5955
         MaxLength       =   50
         TabIndex        =   11
         ToolTipText     =   "Informe a Cidade do Cliente"
         Top             =   2640
         Width           =   2415
      End
      Begin VB.TextBox txtBairroCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   10
         ToolTipText     =   "Informe o Bairro do Cliente"
         Top             =   2640
         Width           =   3135
      End
      Begin VB.TextBox txtComplementoCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   9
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
         TabIndex        =   8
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
         TabIndex        =   7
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
         TabIndex        =   6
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
         TabIndex        =   5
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
         TabIndex        =   4
         ToolTipText     =   "Informe CPF/CNPJ do Cliente"
         Top             =   840
         Width           =   2055
      End
      Begin VB.TextBox txtCelularCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   5955
         MaxLength       =   20
         TabIndex        =   3
         ToolTipText     =   "Informe Celular do Cliente"
         Top             =   3000
         Width           =   2415
      End
      Begin VB.TextBox txtTelefoneCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   20
         TabIndex        =   2
         ToolTipText     =   "Informe Telefone do Cliente"
         Top             =   3000
         Width           =   3135
      End
      Begin VB.CommandButton butCep 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   3000
         Picture         =   "Eventos_OrcamentoCompleto.frx":3AFA
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   1560
         Width           =   375
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   24
         Left            =   8880
         TabIndex        =   13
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
         Picture         =   "Eventos_OrcamentoCompleto.frx":57F4
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   25
         Left            =   6720
         TabIndex        =   14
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
         Picture         =   "Eventos_OrcamentoCompleto.frx":59E6
         BackColor       =   14215660
      End
      Begin MSMask.MaskEdBox MaskCepCliente 
         Height          =   300
         Left            =   1755
         TabIndex        =   15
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
         TabIndex        =   28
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
         TabIndex        =   27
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
         TabIndex        =   26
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
         Left            =   5100
         TabIndex        =   25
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
         TabIndex        =   24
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
         TabIndex        =   23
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
         TabIndex        =   22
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
         TabIndex        =   21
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
         TabIndex        =   20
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
         TabIndex        =   19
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
         TabIndex        =   18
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
         Left            =   5160
         TabIndex        =   17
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
         TabIndex        =   16
         Top             =   3000
         Width           =   945
      End
   End
   Begin VB.TextBox txtAutomatico 
      Appearance      =   0  'Flat
      BackColor       =   &H00C00000&
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   12120
      MaxLength       =   15
      TabIndex        =   117
      Tag             =   "C"
      Top             =   240
      Visible         =   0   'False
      Width           =   495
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
      Left            =   3360
      TabIndex        =   95
      Top             =   86
      Visible         =   0   'False
      Width           =   10575
      Begin VB.TextBox TxtNomeObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   1755
         MaxLength       =   80
         TabIndex        =   104
         Tag             =   "C"
         ToolTipText     =   "Informe o Nome da Obra"
         Top             =   840
         Width           =   5895
      End
      Begin VB.TextBox txtEnderecoObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   100
         TabIndex        =   103
         ToolTipText     =   "Informe o Endereço da obra."
         Top             =   1560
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
         TabIndex        =   102
         ToolTipText     =   "Informe o número do endereço da obra."
         Top             =   1560
         Width           =   735
      End
      Begin VB.TextBox txtComplementoObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   101
         ToolTipText     =   "Informe o complemento da obra (ex. referência, segundo número, lote, quadra)."
         Top             =   1920
         Width           =   6615
      End
      Begin VB.TextBox txtBairroObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   100
         ToolTipText     =   "Informe o Bairro da obra."
         Top             =   2280
         Width           =   2175
      End
      Begin VB.TextBox txtCidadeObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6195
         MaxLength       =   50
         TabIndex        =   99
         ToolTipText     =   "Informe a Cidade da Obra"
         Top             =   2280
         Width           =   2175
      End
      Begin VB.TextBox txtEstadoObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   2
         TabIndex        =   98
         ToolTipText     =   "Informe o Estado da Obra"
         Top             =   2280
         Width           =   735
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
         TabIndex        =   97
         Top             =   840
         Width           =   2295
      End
      Begin VB.CommandButton butCepObra 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   3000
         Picture         =   "Eventos_OrcamentoCompleto.frx":5BC5
         Style           =   1  'Graphical
         TabIndex        =   96
         Top             =   1200
         Width           =   375
      End
      Begin MSMask.MaskEdBox MasCepObra 
         Height          =   300
         Left            =   1755
         TabIndex        =   105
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
         TabIndex        =   106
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
         Picture         =   "Eventos_OrcamentoCompleto.frx":78BF
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   23
         Left            =   4680
         TabIndex        =   107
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
         Picture         =   "Eventos_OrcamentoCompleto.frx":7AB1
         BackColor       =   14215660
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
         TabIndex        =   116
         Top             =   840
         Width           =   630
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
         TabIndex        =   115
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
         Index           =   4
         Left            =   645
         TabIndex        =   114
         Top             =   1560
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
         Index           =   9
         Left            =   1005
         TabIndex        =   113
         Top             =   2280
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
         Index           =   5
         Left            =   1185
         TabIndex        =   112
         Top             =   1200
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
         Index           =   8
         Left            =   5340
         TabIndex        =   111
         Top             =   2280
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
         Index           =   6
         Left            =   240
         TabIndex        =   110
         Top             =   1920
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
         Index           =   10
         Left            =   8910
         TabIndex        =   109
         Top             =   1560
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
         Index           =   11
         Left            =   8565
         TabIndex        =   108
         Top             =   2280
         Width           =   765
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6855
      Left            =   15840
      ScaleHeight     =   6855
      ScaleWidth      =   1455
      TabIndex        =   29
      Top             =   120
      Width           =   1455
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   960
         TabIndex        =   30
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
         Picture         =   "Eventos_OrcamentoCompleto.frx":7C90
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   960
         TabIndex        =   31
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
         Picture         =   "Eventos_OrcamentoCompleto.frx":7E68
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   32
         ToolTipText     =   "Imprimir Orçamento"
         Top             =   1200
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Imprimir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_OrcamentoCompleto.frx":8071
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   33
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
         Picture         =   "Eventos_OrcamentoCompleto.frx":826E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   34
         ToolTipText     =   "Cancelar o Orçamento"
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
         Picture         =   "Eventos_OrcamentoCompleto.frx":8477
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   35
         ToolTipText     =   "Gravar ou Alterar um Orçamento"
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
         Picture         =   "Eventos_OrcamentoCompleto.frx":865E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   36
         ToolTipText     =   "Limpar os campos para um novo Orçamento"
         Top             =   4080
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
         Picture         =   "Eventos_OrcamentoCompleto.frx":87E9
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   37
         ToolTipText     =   "Sair do Orçamento"
         Top             =   4800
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
         Picture         =   "Eventos_OrcamentoCompleto.frx":89CE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   38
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
         Picture         =   "Eventos_OrcamentoCompleto.frx":8BC2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   39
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
         Picture         =   "Eventos_OrcamentoCompleto.frx":8DCE
         BackColor       =   14215660
      End
   End
   Begin VB.Frame Frame2 
      Height          =   5055
      Left            =   0
      TabIndex        =   90
      Top             =   3120
      Width           =   12975
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridOrcamento 
         Height          =   4455
         Left            =   120
         TabIndex        =   91
         ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
         Top             =   480
         Width           =   12780
         _ExtentX        =   22543
         _ExtentY        =   7858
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
         Left            =   120
         TabIndex        =   92
         Top             =   120
         Width           =   11400
      End
   End
   Begin VB.Frame FrameOrcamento 
      Height          =   3135
      Index           =   0
      Left            =   0
      TabIndex        =   51
      Top             =   0
      Width           =   12975
      Begin VB.TextBox txtFaturamento 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   9480
         MaxLength       =   20
         TabIndex        =   121
         ToolTipText     =   "Valor do Frete"
         Top             =   2760
         Width           =   1665
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   11040
         Picture         =   "Eventos_OrcamentoCompleto.frx":8FA8
         Style           =   1  'Graphical
         TabIndex        =   118
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox txtIDCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   11400
         MaxLength       =   15
         TabIndex        =   94
         Tag             =   "C"
         Top             =   600
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   5
         Left            =   11400
         Picture         =   "Eventos_OrcamentoCompleto.frx":ACA2
         Style           =   1  'Graphical
         TabIndex        =   93
         ToolTipText     =   "Cadastro Rápido de Clientes"
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox TxtCliente 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1200
         Locked          =   -1  'True
         MaxLength       =   100
         TabIndex        =   89
         ToolTipText     =   "Local de Entrega"
         Top             =   240
         Width           =   9825
      End
      Begin VB.TextBox txtValorFrete 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   5640
         MaxLength       =   20
         TabIndex        =   87
         ToolTipText     =   "Valor do Frete"
         Top             =   2760
         Width           =   1665
      End
      Begin VB.TextBox txtValorDesconto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1200
         MaxLength       =   20
         TabIndex        =   63
         ToolTipText     =   "Desconto Geral"
         Top             =   2760
         Width           =   1695
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   2
         Left            =   7845
         Picture         =   "Eventos_OrcamentoCompleto.frx":D074
         Style           =   1  'Graphical
         TabIndex        =   62
         ToolTipText     =   "Cadastro Rápido de Clientes"
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   3
         Left            =   9525
         Picture         =   "Eventos_OrcamentoCompleto.frx":F446
         Style           =   1  'Graphical
         TabIndex        =   61
         ToolTipText     =   "Cadastro Rápido de Obras"
         Top             =   1320
         Width           =   375
      End
      Begin VB.TextBox txtBairro 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   60
         Tag             =   "C"
         Top             =   960
         Width           =   3975
      End
      Begin VB.TextBox txtEndereco 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   59
         Tag             =   "C"
         Top             =   600
         Width           =   8295
      End
      Begin VB.TextBox txtCidade 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6120
         MaxLength       =   50
         TabIndex        =   58
         Tag             =   "C"
         Top             =   960
         Width           =   3375
      End
      Begin VB.TextBox txtEstado 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   10320
         MaxLength       =   2
         TabIndex        =   57
         Tag             =   "C"
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox txtDiasContrato 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   4680
         MaxLength       =   20
         TabIndex        =   56
         ToolTipText     =   "Dias para"
         Top             =   2040
         Width           =   735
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
         TabIndex        =   55
         ToolTipText     =   "Vencimento da Locação"
         Top             =   2040
         Width           =   1215
      End
      Begin VB.TextBox txtObservação 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1200
         MaxLength       =   255
         TabIndex        =   54
         ToolTipText     =   "Observação"
         Top             =   2400
         Width           =   9975
      End
      Begin VB.TextBox txtNumero 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   10320
         MaxLength       =   15
         TabIndex        =   53
         Tag             =   "C"
         Top             =   600
         Width           =   735
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   8280
         Picture         =   "Eventos_OrcamentoCompleto.frx":11818
         Style           =   1  'Graphical
         TabIndex        =   52
         ToolTipText     =   "Pesquisa de Clientes"
         Top             =   240
         Width           =   375
      End
      Begin SimpleCombo.Combo comboObra 
         Height          =   315
         Left            =   1200
         TabIndex        =   64
         ToolTipText     =   "Informe  a Obra do cliente."
         Top             =   1320
         Width           =   8325
         _ExtentX        =   14684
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
         Left            =   1200
         TabIndex        =   65
         Top             =   1680
         Width           =   8295
         _ExtentX        =   14631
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
         Left            =   1200
         TabIndex        =   66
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
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Faturamento:"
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
         Left            =   8040
         TabIndex        =   120
         Top             =   2760
         Width           =   1350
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
         Left            =   3720
         TabIndex        =   88
         Top             =   2760
         Width           =   1830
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
         Left            =   45
         TabIndex        =   79
         Top             =   2760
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
         Left            =   330
         TabIndex        =   78
         Top             =   240
         Width           =   765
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
         TabIndex        =   77
         Top             =   1320
         Width           =   555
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
         TabIndex        =   76
         Top             =   1680
         Width           =   1020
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
         TabIndex        =   75
         Top             =   600
         Width           =   1005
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
         TabIndex        =   74
         Top             =   960
         Width           =   645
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
         Left            =   5280
         TabIndex        =   73
         Top             =   960
         Width           =   750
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
         Left            =   9840
         TabIndex        =   72
         Top             =   960
         Width           =   345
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
         TabIndex        =   71
         Top             =   2040
         Width           =   615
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
         Left            =   4080
         TabIndex        =   70
         Top             =   2040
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
         Index           =   19
         Left            =   6720
         TabIndex        =   69
         Top             =   2040
         Width           =   1530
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
         TabIndex        =   68
         Top             =   2400
         Width           =   540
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
         Left            =   9840
         TabIndex        =   67
         Top             =   600
         Width           =   330
      End
   End
   Begin VB.Frame Frame1 
      Height          =   8175
      Left            =   13080
      TabIndex        =   40
      Top             =   0
      Width           =   2415
      Begin VB.TextBox vrtStatus 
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
         ForeColor       =   &H00404040&
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   85
         ToolTipText     =   "Status do Orçamento"
         Top             =   1680
         Width           =   2055
      End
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
         TabIndex        =   41
         ToolTipText     =   "Nome do usuário que elaborou o Orçamento"
         Top             =   2400
         Width           =   2055
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   10
         Left            =   120
         TabIndex        =   119
         ToolTipText     =   "Gerar Contrato"
         Top             =   3480
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1720
         Caption         =   "Gerar Contrato"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_OrcamentoCompleto.frx":13BEA
         BackColor       =   14215660
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Status"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   11
         Left            =   825
         TabIndex        =   86
         Top             =   1440
         Width           =   735
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Orçamento Nº:"
         BeginProperty Font 
            Name            =   "Verdana"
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
         TabIndex        =   84
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label LabelCodigo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "00"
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
         Left            =   120
         TabIndex        =   83
         ToolTipText     =   "Número do Orçamento."
         Top             =   480
         Width           =   2055
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Data Atual"
         BeginProperty Font 
            Name            =   "Verdana"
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
         Left            =   0
         TabIndex        =   82
         ToolTipText     =   "Data atual do orçamento."
         Top             =   960
         Width           =   2070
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
         TabIndex        =   50
         Top             =   6960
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
         TabIndex        =   49
         Top             =   6720
         Width           =   1395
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
         TabIndex        =   48
         Top             =   7680
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Orçamento:"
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
         TabIndex        =   47
         Top             =   7395
         Width           =   1560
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
         TabIndex        =   46
         Top             =   5640
         Width           =   2010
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
         TabIndex        =   45
         Top             =   5400
         Width           =   1875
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
         TabIndex        =   44
         Top             =   2160
         Width           =   1185
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Deslocamento"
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
         TabIndex        =   43
         Top             =   6000
         Width           =   1845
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
         TabIndex        =   42
         Top             =   6360
         Width           =   2010
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   15600
      TabIndex        =   80
      Top             =   7560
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
      Picture         =   "Eventos_OrcamentoCompleto.frx":13DD7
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
      TabIndex        =   81
      Top             =   0
      Width           =   2580
   End
End
Attribute VB_Name = "Orcamento_EquipamentosCompleto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Dim rstOrcamento As New ADODB.Recordset
Dim rstOrcamentoEquipamento As New ADODB.Recordset
Dim rstEquipamento As New ADODB.Recordset
Dim cmdEquipamento As New ADODB.Command
Dim sqlOrcamento, IncluirFatura As String
Dim sqlOrcamentoEquipamento As String
Dim IDOrcamento As Long
Dim IDObra As Long
Dim FlagEquipamentoValor As Boolean
Dim WhereIm As Boolean
Dim CountDetalhes As Integer
Dim ValorAtual As Double
Dim QtdeEquipamento As Integer
Dim IDCliente As Long
Dim FlagClienteBloqueado As Boolean
Private Sub ScomboObra()
                  
        Dim rstObra As New ADODB.Recordset
        Dim cmdObra As New ADODB.Command
        comboObra.Clear
        If txtIDCliente.Text = "" Then Exit Sub
        
        Set cmdObra.ActiveConnection = CnnConexao
            cmdObra.CommandText = "SP_ReturnObrasCliente"
        Set rstObra = cmdObra.Execute(, txtIDCliente.Text, adCmdStoredProc)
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

Private Sub StoAbrirTabelasAuxiliares()
On Error GoTo ErrorAbrirTabelas

        Let sqlOrcamentoEquipamento = "Select * From Eventos_OrcamentosEquipamentosItens " & _
                                      "Where (((Eventos_OrcamentosEquipamentosItens.FlagExclusao)=False) and ((Eventos_OrcamentosEquipamentosItens.ID_Empresa)=" & EmpresaID & "))"
        Set rstOrcamentoEquipamento = CreateObject("ADODB.RecordSet")
        Set rstOrcamentoEquipamento.ActiveConnection = CnnConexao
            rstOrcamentoEquipamento.Open sqlOrcamentoEquipamento, , adOpenKeyset, adCmdTable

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
          Set rstVerificaClienteBloqueado = cmdVerificaClienteBloqueado.Execute(, txtIDCliente.Text, adCmdStoredProc)
          With rstVerificaClienteBloqueado
               If .RecordCount > 0 Then
                  Do While Not .EOF
                      If !ID_Situacao = 2 Then
                            MsgBox "Cliente Bloqueado. Motivo " & !Motivo, vbExclamation + vbOKOnly, "Cliente com Bloqueio"
                            FlagClienteBloqueado = True
                            Exit Sub
                      End If
                      .MoveNext
                  Loop
               End If
          End With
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

Private Sub SCombos()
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
                     .Find "ID_OrcamentoEquipamentos=" & Busca
                     If Not .EOF Then
                        SToLoad
                     Else
                         S_ErroBox "Nenhum Orçamento foi encontrado com o número pedido.", _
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

Private Sub actDataInicioContrato_GotFocus()
        With actDataInicioContrato
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub actDataInicioContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtDiasContrato.SetFocus
End Sub

Private Sub actDataInicioContrato_LostFocus()
        actDataInicioContrato.BackColor = IniColorLostFocus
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
                TxtNomeObra.Text = IIf(IsNull(txtCliente.Text), vbNullString, txtCliente.Text)
                txtEnderecoObra.Text = IIf(IsNull(txtEndereco.Text), vbNullString, txtEndereco.Text)
                txtNroObra.Text = IIf(IsNull(txtNroCliente.Text), vbNullString, txtNroCliente.Text)
                txtBairroObra.Text = IIf(IsNull(txtBairro.Text), vbNullString, txtBairro.Text)
                txtCidadeObra.Text = IIf(IsNull(txtCidade.Text), vbNullString, txtCidade.Text)
                txtEstadoObra.Text = IIf(IsNull(txtEstado.Text), vbNullString, txtEstado.Text)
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
             
               Case 2
                      FrameCadastroClientes.Visible = True
                      FrameCadastroClientes.Top = 1560
                      txtCnpjCliente.SetFocus

               Case 3
                    If txtIDCliente.Text > 0 Then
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
                      FrameCadastroClientes.Visible = True
                      FrameCadastroClientes.Top = 1560
                      txtCnpjCliente.SetFocus
        End Select
End Sub


Private Sub CommandButtonTable_Click(Index As Integer)
         With ToolsSensitiveSearchCadastros
               .PassVarWhoForm = Me.Name
               .PassVarWhoField = "Cliente"
               .Show
         End With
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

        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        Select Case Index
               Case 25: FrameCadastroClientes.Visible = False: SCadastroCliente
               Case 24: FrameCadastroClientes.Visible = False
               Case 23: FrameCadastroObras.Visible = False: SCadastroObra
               Case 22: FrameCadastroObras.Visible = False: comboObra.SetFocus
               Case 12: SCalculoTotalNaGrade
               Case 10: SGerarContrato
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave False
               Case 6: SToExclude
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


Private Sub SGerarContrato()
        If Val(LabelCodigo.Caption) = 0 Then Exit Sub
        If MsgBox("Deseja realmente Gerar um Contrato deste Orçamento?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToNaoConfirma

        CnnConexao.Execute "Update Eventos_OrcamentosEquipamentos Set FlagAprovado =  true" & _
                           " Where ID_OrcamentoEquipamentos = " & LabelCodigo.Caption
        
        VendasOrcamentos.Show
        VendasOrcamentos.txtOrcamento.Text = LabelCodigo.Caption
        SToExit
        
GoSToNaoConfirma:

End Sub

Private Sub MSHFlexGridOrcamento_GotFocus()
        WhereIm = True
End Sub


Private Sub SCalculoTotalNaGrade()

          On Error Resume Next

          Dim pContadorLoop As Currency
          Dim xQuantidade As Integer
          Dim xValor As Currency

          If txtValorDesconto.Text = "" Then txtValorDesconto.Text = 0
          LabelTotalEquipamento.Caption = "0,00"
          LabelTotalFreteSeguro.Caption = "0,00"
          LabelTotalOrcamento.Caption = "0,00"
          With MSHFlexGridOrcamento
                For pContadorLoop = 1 To .Rows - 1
                    .TextMatrix(pContadorLoop, 6) = Format((IIf(Trim(.TextMatrix(pContadorLoop, 4)) = vbNullString, 0, .TextMatrix(pContadorLoop, 4)) _
                                                 * IIf(Trim(.TextMatrix(pContadorLoop, 5)) = vbNullString, 0, .TextMatrix(pContadorLoop, 5))), cMaskCurrency)

                     LabelTotalEquipamento.Caption = Format(CDbl(LabelTotalEquipamento.Caption) + CDbl(.TextMatrix(pContadorLoop, 6)), cMaskCurrency)
                     
                Next
          End With
          LabelTotalFreteSeguro.Caption = Format(IIf(IsNull(txtValorFrete.Text), 0, CDbl(txtValorFrete.Text)), cMaskCurrency)
          LabelTotalOrcamento.Caption = Format(CDbl(LabelTotalEquipamento.Caption) + CDbl(txtValorFrete.Text) - CDbl(LabelTotalDesconto.Caption), cMaskCurrency)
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
             .Col = 1: .Text = "Código": .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignLeftCenter
             .Col = 2: .Text = "Descrição": .ColWidth(2) = 6000: .ColAlignment(2) = flexAlignLeftCenter
             .Col = 3: .Text = "Unid.": .ColWidth(3) = 700: .ColAlignment(3) = flexAlignLeftCenter
             .Col = 4: .Text = "Qtde": .ColWidth(4) = 1000: .ColAlignment(4) = flexAlignRightCenter
             .Col = 5: .Text = "Valor Unitário": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignRightCenter
             .Col = 6: .Text = "ValorTotal": .ColWidth(6) = 1530: .ColAlignment(6) = flexAlignRightCenter
             .Col = 7: .ColWidth(7) = 0
             .Row = 1: .Col = 2
         End With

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
                      If txtIDCliente.Text = 0 Then
                         S_ErroBox "O Cliente não foi informado.", _
                                   "É necessário informar um cliente para o Pedido.", _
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
                    Case "Cnpj": txtCnpjCliente.SetFocus
                    Case "Cliente": txtCliente.SetFocus
                    Case "CepCadastroCliente": FrameCadastroClientes.Visible = True: FrameCadastroClientes.Top = 120: MaskCepCliente.SetFocus
                    Case "Obra": comboObra.SetFocus
                    Case "VencimentoLocacao": txtDiasContrato.SetFocus
            End Select
          End If

          FOrcamento = Flag
          S_EndOFMessage
End Function

Private Sub SToExclude()

        On Error GoTo errGoSToExclude
        Dim SituacaoAnterior As String

        If Trim(LabelCodigo.Caption) = vbNullString Then
           S_ErroBox "Não existe Pedido carregado no momento.", _
                     "Carregue o Pedido que deseja Cancelar.", _
                     "Cancelar cancelada..."
           GoTo GoSToExclude
        End If
        
       
        If MsgBox("Deseja realmente Cancelar este Orçamento?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

         S_Message "Excluindo registro..."
                   With rstOrcamento
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_OrcamentoEquipamentos = " & LabelCodigo.Caption
                        If Not .EOF Then
                           !Situacao = "CANCELADO"
                           !FlagExclusao = True
                           !LoginExclusao = pUsuarioLogado
                           !DataExclusao = Date
                           !HoraExclusao = time
                           .Update
                           .Requery
                            MsgBox "Cancelamento concluido com sucesso.", vbExclamation, "Cancelamento!"
                         End If
                    End With

GoSToExclude:

errGoSToExclude:
             S_EndOFMessage
End Sub

Private Sub SToSearch()

       If WhereIm Then
                With ToolsSensitiveSearchCadastros
                     .PassVarWhoForm = Me.Name
                     .PassVarWhoField = "Equipamentos"
                     .Show
                End With
        Else
               With ToolsSensitiveSearchCadastros
                    .PassVarWhoForm = Me.Name
                    .PassVarWhoField = "ID"
                    .Show
               End With
        End If
        S_EndOFMessage
End Sub

Private Sub SToReport()
          Dim WhatReport As String

          If LabelCodigo.Caption = vbNullString Then Exit Sub

          S_Message "Verificando existencia da estrutura do relatório"
                    WhatReport = IniPathStructureReport & "rptOrcamentoCompleto.rpt"
                    If Dir(WhatReport) = vbNullString Then
                       S_ErroBox "Não foi localizado o arquivo de Estrutura do relatório no caminho: " & IniPathStructureReport, _
                                 "Vá a configuração do seu sistema na Aba Caminhos, informe quem que pasta estão os relatórios.", _
                                 "Validação de relatório"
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

                    S_ImpPreview

          S_Message "Carregando View do Relatório..."
                    pCrystalReport.RecordSelectionFormula = "{Eventos_OrcamentosEquipamentos.FlagExclusao}=False " & _
                                                            " and {Eventos_OrcamentosEquipamentos.ID_OrcamentoEquipamentos} = " & LabelCodigo.Caption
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
         On Error GoTo errGoSToLoad

         SToNew

         With rstOrcamento
                If .RecordCount = 0 Then GoTo GoSToLoad

                IDObra = IIf(IsNull(!ID_Obra), 0, !ID_Obra)
                IDCliente = IIf(IsNull(!ID_Cliente), 0, !ID_Cliente)
                LabelCodigo.Caption = F_Zero(CStr(!ID_OrcamentoEquipamentos), 5)
                vrtStatus.Text = IIf(!FlagAprovado, "APROVADO", "ORÇAMENTO")
                IDOrcamento = !ID_OrcamentoEquipamentos
                txtIDCliente.Text = IIf(IsNull(!ID_Cliente), 0, !ID_Cliente)
                ComboVendedor.id = IIf(IsNull(!ID_Vendedor), 0, !ID_Vendedor)
                comboObra.id = IIf(IsNull(!ID_Obra), 0, !ID_Obra)
                actDataInicioContrato.Text = IIf(IsNull(!DataInicioContrato), vbNullString, !DataInicioContrato)
                txtDiasContrato.Text = IIf(IsNull(!DiasContrato), vbNullString, !DiasContrato)
                txtVencimentoLocacao.Text = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
                If Not IsNull(!Faturamento) Then txtFaturamento.Text = !Faturamento
                If Not IsNull(!Observacao) Then txtObservação.Text = !Observacao
                If Not IsNull(!Elaborado) Then vrtElaborado.Text = !Elaborado
                If Not IsNull(!TotalEquipamento) Then LabelTotalEquipamento.Caption = Format(!TotalEquipamento, cMaskCurrency)
                If Not IsNull(!ValorDesconto) Then LabelTotalDesconto.Caption = Format(!ValorDesconto, cMaskCurrency)
                If Not IsNull(!ValorDesconto) Then txtValorDesconto.Text = Format(!ValorDesconto, cMaskCurrency)
                If Not IsNull(!TotalOrcamento) Then LabelTotalOrcamento.Caption = Format(!TotalOrcamento, cMaskCurrency)
                If Not IsNull(!TotalOrcamento) Then ValorAtual = Format(!TotalOrcamento, cMaskCurrency)

                If Not IsNull(!ValorFrete) Then txtValorFrete.Text = Format(!ValorFrete, cMaskCurrency)
                If Not IsNull(!DataCadastro) Then LabelOrcamento(8).Caption = !DataCadastro
         End With
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command

         SGradeTitulo
          
         SqlView = "SELECT * From Eventos_OrcamentosEquipamentosItens "
         SqlView = SqlView & " WHERE Eventos_OrcamentosEquipamentosItens.FlagExclusao=False "
         SqlView = SqlView & " AND Eventos_OrcamentosEquipamentosItens.ID_OrcamentoEquipamento = " & IDOrcamento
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
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 4) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 5) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 6) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 7) = !ID_OrcamentoEquipamento
                            S_FlexGridColor MSHFlexGridOrcamento
                            MSHFlexGridOrcamento.AddItem vbNullString
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With

         SCalculoTotalNaGrade
         txtCliente.SetFocus

GoSToLoad:
         S_EndOFMessage
         Exit Sub

errGoSToLoad:
        S_EndOFMessage
End Sub

Private Sub SToSave(Silent As Boolean)
        On Error GoTo errGoSToSave
        Dim DataExpirar As Date

        If vrtStatus.Text = "CANCELADO" Then
                MsgBox "Este Orçamento foi cancelado." & vbCrLf & vbCrLf & "Não pode ser mais alterado.", vbCritical, "Verificação de Dados"
                Exit Sub
        End If
        Dim InclusaoOrcamento As Boolean

        S_Message "Consistencia dos dados..."
                 If Not FOrcamento("Cliente") Then GoTo GoSToSave
                 If Not FOrcamento("Obra") Then GoTo GoSToSave
                 If Not FOrcamento("VencimentoLocacao") Then GoTo GoSToSave
                 StoAbrirTabelasAuxiliares

                 SCalculoTotalNaGrade

                 DataExpirar = DateAdd("d", 5, DataDemo)

                 If Format(DataExpirar, "yyyy/mm/dd") < Format(actDataInicioContrato.Text, "yyyy/mm/dd") Then
                          MsgBox "Erro ao abrir arquivo de Orçamentos. Chame o suporte tecnico.", vbExclamation + vbOKOnly, "Consistencia de Dados"
                          Exit Sub
                 End If

        S_Message "Gravando"
                  With rstOrcamento
                       If Trim(LabelCodigo.Caption) = vbNullString Or LabelCodigo.Caption = "00" Then
                          .AddNew
                          InclusaoOrcamento = True
                       Else
                          .Find "ID_OrcamentoEquipamentos=" & LabelCodigo.Caption
                          If Not .EOF Then
                             If Not Silent Then
                                    If MsgBox("Orçamento já Cadastrado!" & vbCrLf & _
                                       "Deseja realmente Alterar?", _
                                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                       "Pedido de Alteração.") = vbNo Then GoTo GoSToSave
                                    End If
                              End If
                           End If
                           InclusaoOrcamento = False

                           CnnConexao.BeginTrans
                           Rem *** GRAVANDO CABEÇA DO ORÇAMENTO ***
                           !ID_Empresa = EmpresaID
                           !ID_Cliente = txtIDCliente.Text
                           !ID_Obra = comboObra.id
                           !Elaborado = pUsuarioLogado
                           !Situacao = vrtStatus.Text
                           !ID_Vendedor = ComboVendedor.id
                           !DataInicioContrato = IIf(Trim(actDataInicioContrato.Text) = vbNullString, Null, actDataInicioContrato.Text)
                           !DiasContrato = IIf(Trim(txtDiasContrato.Text) = vbNullString, Null, txtDiasContrato.Text)
                           !DataVencimentoLocacao = IIf(Trim(txtVencimentoLocacao.Text) = vbNullString, Null, txtVencimentoLocacao.Text)
                           !Faturamento = IIf(IsNull(txtFaturamento.Text), vbNullString, txtFaturamento.Text)
                           !Observacao = IIf(Trim(txtObservação.Text) = vbNullString, Null, txtObservação.Text)
                           !ValorDesconto = CDbl(IIf(Trim(txtValorDesconto.Text) = vbNullString, "0", txtValorDesconto.Text))
                           !ValorFrete = CDbl(IIf(Trim(txtValorFrete.Text) = vbNullString, "0", txtValorFrete.Text))
                           !TotalEquipamento = CDbl(IIf(Trim(LabelTotalEquipamento.Caption) = vbNullString, "0", LabelTotalEquipamento.Caption))
                           !TotalOrcamento = CDbl(IIf(Trim(LabelTotalOrcamento.Caption) = vbNullString, "0", LabelTotalOrcamento.Caption))
                           !FlagOrcamentoCompleto = 1
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                           If InclusaoOrcamento Then .Requery

                           Let IDOrcamento = !ID_OrcamentoEquipamentos
                           LabelCodigo.Caption = !ID_OrcamentoEquipamentos
                        'End If
                     End With
                     CnnConexao.Execute "Delete * from Eventos_OrcamentosEquipamentosItens Where ID_OrcamentoEquipamento = " & LabelCodigo.Caption

                     Rem *** ITEM DO ORÇAMENTO **************************
                       Dim AxContrato As String
                       S_Message "Gravando os detalhes do Orçamento"
                       With MSHFlexGridOrcamento
                             For CountDetalhes = 1 To .Rows - 1
                                     If .TextMatrix(CountDetalhes, 0) <> "" Then
                                                 rstOrcamentoEquipamento.AddNew
                                                 rstOrcamentoEquipamento!ID_OrcamentoEquipamento = IDOrcamento
                                                 rstOrcamentoEquipamento!ID_Equipamento = .TextMatrix(CountDetalhes, 0)
                                                 rstOrcamentoEquipamento!Codigo = .TextMatrix(CountDetalhes, 1)
                                                 rstOrcamentoEquipamento!Equipamento = IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2))
                                                 rstOrcamentoEquipamento!Unidade = IIf(Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString, Null, .TextMatrix(CountDetalhes, 3))
                                                 rstOrcamentoEquipamento!quantidade = IIf(Trim(.TextMatrix(CountDetalhes, 4)) = vbNullString, 0, .TextMatrix(CountDetalhes, 4))
                                                 rstOrcamentoEquipamento!ValorUnitario = IIf(Trim(.TextMatrix(CountDetalhes, 5)) = vbNullString, 0, CDbl(.TextMatrix(CountDetalhes, 5)))
                                                 rstOrcamentoEquipamento!ValorTotal = IIf(Trim(.TextMatrix(CountDetalhes, 6)) = vbNullString, 0, CDbl(.TextMatrix(CountDetalhes, 6)))
                                                 rstOrcamentoEquipamento.Update
                                                 rstOrcamentoEquipamento.Requery
                                   End If
                               Next
                         End With


                         'Se o valor do Orçamento for Alterado - Alterar o Valor da Fatura e no Financeiro
                         Dim TotalConsistencia As Double
                         TotalConsistencia = rstOrcamento!TotalEquipamento + rstOrcamento!ValorFrete - rstOrcamento!ValorDesconto
                         If Format(rstOrcamento!TotalOrcamento, cMaskCurrency) <> Format(TotalConsistencia, cMaskCurrency) Then
                            'MsgBox "EFETUANDO AJUSTE DE VALOR. VALOR TOTAL DIVERGENTE "
                             CnnConexao.Execute "Update Eventos_OrcamentosEquipamentos Set TotalOrcamento = " & Replace(Replace(TotalConsistencia, ".", ""), ",", ".") & _
                                                " Where ID_OrcamentoEquipamentos = " & IDOrcamento
                         End If

                         CnnConexao.CommitTrans
                         If Not Silent Then MsgBox "Orçamento Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                         rstOrcamento.Close
                         Set rstOrcamento = Nothing

                         Set rstOrcamento = CreateObject("ADODB.RecordSet")
                         Set rstOrcamento.ActiveConnection = CnnConexao
                             rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable

                         If Not Silent Then txtAutomatico.Text = LabelCodigo.Caption

GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
         CnnConexao.RollbackTrans
         MsgBox "Ocorreu um erro ao gerar o Pedido. Verifique os dados digitados!", vbExclamation + vbOKOnly, "Consistência de Dados"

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
             If Trim(LabelCodigo.Caption) <> vbNullString Then
                   .Find "ID_OrcamentoEquipamentos = " & LabelCodigo.Caption
                   If Not .EOF Then

                           CnnConexao.BeginTrans

                           Rem *** GRAVANDO CABEÇA DO ORÇAMENTO ***
                           !ID_Empresa = EmpresaID
                           !ID_Cliente = txtIDCliente.Text
                           !ID_Obra = comboObra.id
                           !Elaborado = pUsuarioLogado
                           !Situacao = vrtStatus.Text
                           !ID_Vendedor = ComboVendedor.id
                           !DataInicioContrato = IIf(Trim(actDataInicioContrato.Text) = vbNullString, Null, actDataInicioContrato.Text)
                           !DiasContrato = IIf(Trim(txtDiasContrato.Text) = vbNullString, Null, txtDiasContrato.Text)
                           !DataVencimentoLocacao = IIf(Trim(txtVencimentoLocacao.Text) = vbNullString, Null, txtVencimentoLocacao.Text)
                           !Observacao = IIf(Trim(txtObservação.Text) = vbNullString, Null, txtObservação.Text)
                           !TotalEquipamento = CDbl(IIf(Trim(LabelTotalEquipamento.Caption) = vbNullString, "0", LabelTotalEquipamento.Caption))
                           !TotalOrcamento = CDbl(IIf(Trim(LabelTotalOrcamento.Caption) = vbNullString, "0", LabelTotalOrcamento.Caption))
                           !ValorDesconto = CDbl(IIf(Trim(txtValorDesconto.Text) = vbNullString, "0", txtValorDesconto.Text))
                           If Trim(LabelCodigo.Caption) = vbNullString Then !ID_Situacao = 1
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
        IDCliente = 0
        txtFaturamento.Text = "A VISTA"
        txtValorDesconto.Text = 0
        txtValorFrete.Text = 0
        vrtStatus.Text = "ORÇAMENTO"
        actDataInicioContrato.Text = Date
        LabelOrcamento(8).Caption = Date
        LabelCodigo.Caption = "00"
        LabelTotalEquipamento.Caption = "0,00"
        LabelTotalFreteSeguro.Caption = "0,00"
        LabelTotalDesconto.Caption = "0,00"
        LabelTotalOrcamento.Caption = "0,00"
        FlagClienteBloqueado = False

        SGradeTitulo

        txtCliente.SetFocus
errGoSToNew:
    S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub MSHFlexGridOrcamento_DblClick()
        On Error GoTo ErrorDblClick
        With MSHFlexGridOrcamento
             .Col = 1: Let SqlView = .Text
             .Col = 2: Let SqlView = SqlView & " - " & .Text
             If Len(Trim(.Text)) = 0 Then
                MsgBox "Não há informações nesta linha. Escolha uma linha com dados para exluir.", vbCritical, "Verificação de Dados"
                Exit Sub
             End If
              If .TextMatrix(.Row, 7) = "" Then
                        If MsgBox(SqlView & vbCrLf & vbCrLf & "Deseja Realmente EXCLUIR este Equipamento da Grade?" & vbCrLf & vbCrLf & "Atenção: Este equipamento ficará livre para Locação.", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo ErrorDblClick
                        If Val(LabelCodigo.Caption) = 0 Then
                                Dim CountDetalhes As Integer
                                With MSHFlexGridOrcamento
                                     .RemoveItem .Row
                                End With
                        End If

              Else

                         If MsgBox(SqlView & vbCrLf & vbCrLf & "Deseja Realmente EXCLUIR este Equipamento da Grade?" & vbCrLf & vbCrLf, vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo ErrorDblClick
                        If .Row > 0 Then
                           CnnConexao.Execute "Delete from Eventos_OrcamentosEquipamentosItens where ID_OrcamentoEquipamento = " & .TextMatrix(.Row, 7)
                           .RemoveItem .Row
                           .AddItem vbNullString
                        End If
            End If
            SCalculoTotalNaGrade
        End With

ErrorDblClick:
        S_EndOFMessage
End Sub

Private Sub MSHFlexGridOrcamento_KeyPress(KeyAscii As Integer)

          On Error GoTo errMshfDetalhesKeyPress

          Dim Axcont As Integer
          Dim CelulaAnterior As Integer
          Dim EquipaAnt As String
          Dim EquipamentoLancado As Boolean
          Dim Cmd As New ADODB.Command

          With MSHFlexGridOrcamento
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 1 'Código
                                        If Trim(.Text) = vbNullString Then
                                            .Col = 1: .SetFocus
                                            Exit Sub
                                        Else
                                           Set cmdEquipamento.ActiveConnection = CnnConexao
                                               cmdEquipamento.CommandText = "SPVendas_ReturnEquipamentoOrcamento"
                                           Set rstEquipamento = cmdEquipamento.Execute(, Array(.TextMatrix(.Row, .Col), EmpresaID), adCmdStoredProc)
                                           If rstEquipamento.RecordCount > 0 Then
                                              .TextMatrix(.Row, 0) = rstEquipamento!ID_Produto
                                              .TextMatrix(.Row, 2) = IIf(IsNull(rstEquipamento!Descricao), vbNullString, rstEquipamento!Descricao)
                                              .TextMatrix(.Row, 3) = IIf(IsNull(rstEquipamento!UnidadeMedia), vbNullString, rstEquipamento!UnidadeMedia)
                                              If .TextMatrix(.Row, 4) = vbNullString Then .TextMatrix(.Row, 4) = vbNullString
                                              .TextMatrix(.Row, 5) = Format(FReturnValorFaixa(.TextMatrix(.Row, 0), IIf(Len(Trim(txtDiasContrato.Text)) = 0, 0, txtDiasContrato.Text)), cMaskCurrency)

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


                                    Case 2 'Descricao
                                            .Col = 3
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                                                                     
                                    Case 3 'Unidade
                                          .Col = 4
                                   
                                    Case 4 'Quantidade
                                           If Trim(.Text) = vbNullString Then .Text = 1
                                           QtdeEquipamento = .Text
                                           
                                           QtdeEquipamento = 0
                                           If Trim(.Text) = vbNullString Then
                                              S_ErroBox "Não foi informado a quantidade locada.", _
                                                        "Informe quantidade locada.", _
                                                        "Validações de Campos"
                                              .Col = 5: .SetFocus
                                           Else
                                              .TextMatrix(.Row, 7) = Format(FReturnValorFaixa(.TextMatrix(.Row, 0), IIf(Len(Trim(txtDiasContrato.Text)) = 0, 0, txtDiasContrato.Text)), cMaskCurrency)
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
                                               Let FlagEquipamentoValor = False
                                               .Text = Format(.Text, cMaskCurrency)
                                               .TextMatrix(.Row, 6) = Format((IIf(Trim(.TextMatrix(.Row, 4)) = vbNullString, 0, .TextMatrix(.Row, 4))) _
                                                                 * IIf(Trim(.TextMatrix(.Row, 5)) = vbNullString, 0, .TextMatrix(.Row, 5)), cMaskCurrency)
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
                                           S_ToMarkActiveCell MSHFlexGridOrcamento.Col, MSHFlexGridOrcamento.Row, MSHFlexGridOrcamento
                                           .Col = 1: .SetFocus
                                   End Select
                           Case vbKeyBack
                                If .Col = 1 Or .Col = 2 Or .Col = 4 Then
                                   If Trim(.Text) <> vbNullString Then
                                      S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                      .Text = Left(.Text, Len(.Text) - 1)
                                   End If
                                End If
                                If .Col = 5 Or .Col = 6 Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                   .Text = vbNullString
                                End If
                           Case 44
                                If EmpresaCNPJ <> "35.343.585/0001-27" Then
                                   If .Col = 1 Or .Col = 3 Or .Col = 4 Or .Col = 5 Then .Text = .Text + Chr(KeyAscii)
                                Else
                                   If .Col = 1 Or .Col = 2 Or .Col = 3 Or .Col = 4 Or .Col = 5 Then .Text = .Text + Chr(KeyAscii)
                                End If
                           Case Else
                                If .Col = 1 Or .Col = 2 Or .Col = 3 Then
                                   .Text = .Text + Chr(KeyAscii)
                                Else
                                   If EmpresaCNPJ <> "35.343.585/0001-27" Then
                                        If .Col = 4 Or .Col = 5 Then
                                           If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                                        End If
                                   Else
                                        If .Col = 2 Or .Col = 3 Or .Col = 5 Then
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

Private Sub txtAutomatico_Change()

        If Trim(txtAutomatico.Text) <> vbNullString Then
           With rstOrcamento
                If .RecordCount > 0 Then .MoveFirst
                   .Find "ID_OrcamentoEquipamentos=" & txtAutomatico.Text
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

Private Sub txtCliente_GotFocus()
       With txtCliente
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtIDCliente.Text <> "" Then ScomboObra
           comboObra.SetFocus
         End If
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

Private Sub txtFaturamento_GotFocus()
        With txtFaturamento
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtFaturamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              With MSHFlexGridOrcamento
                   .Col = 1
                   .Row = 1
                   .SetFocus
              End With
        End If
End Sub

Private Sub txtFaturamento_LostFocus()
         txtFaturamento.BackColor = IniColorLostFocus
End Sub

Private Sub txtIDCliente_Change()
On Error GoTo ErroIDCliente
        If txtIDCliente.Text <> "" Then
            Dim rstCliente As New ADODB.Recordset
            SqlView = "SELECT Cadastro_Clientes.ID_Cliente, Cadastro_Clientes.Cnpj, Cadastro_Clientes.InscricaoEstadual, Cadastro_Clientes.Nome, Cadastro_Clientes.Endereco, Cadastro_Clientes.Numero, Cadastro_Clientes.Bairro, Cadastro_Clientes.Cidade, Cadastro_Clientes.Estado, Cadastro_Clientes.Contato, Cadastro_Clientes.Telefone"
            SqlView = SqlView & " From Cadastro_Clientes "
            SqlView = SqlView & " WHERE Cadastro_Clientes.FlagExclusao=False "
            SqlView = SqlView & " AND Cadastro_Clientes.ID_Cliente = " & txtIDCliente.Text
            Set rstCliente = CreateObject("ADODB.RecordSet")
            Set rstCliente.ActiveConnection = CnnConexao
               rstCliente.Open SqlView, , adOpenKeyset, adCmdTable
            With rstCliente
                   If .RecordCount > 0 Then
                       If Not IsNull(!Nome) Then txtCliente.Text = !Nome
                       If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                       If Not IsNull(!numero) Then txtNumero.Text = !numero
                       If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                       If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                       If Not IsNull(!Estado) Then txtEstado.Text = !Estado
                   End If
            End With
            rstCliente.Close
            ScomboObra
        End If
        
        S_EndOFMessage
        
ErroIDCliente:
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
              txtValorFrete.SetFocus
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
        If KeyAscii = vbKeyReturn Then txtValorDesconto.SetFocus
End Sub

Private Sub txtObservação_LostFocus()
         txtObservação.BackColor = IniColorLostFocus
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
              txtFaturamento.SetFocus
         End If
End Sub

Private Sub txtValorFrete_LostFocus()
        txtValorFrete.BackColor = IniColorLostFocus
        If Len(Trim(txtValorFrete.Text)) = 0 Then txtValorFrete.Text = 0
        SCalculoTotalNaGrade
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

        S_Message "Acionando Janela de Orçamentos..."
                  Let VersaoWin = "Orçamentos de Locação / Vendas."
                  Me.Left = (HBSLoc.Width - Me.Width) / 2
                  Me.Top = 60
                  Me.Caption = VersaoWin
                  S_BackColor Me
                  Show
                  vrtStatus.BackColor = RGB(192, 223, 239)
                  vrtElaborado.BackColor = RGB(192, 223, 239)
                  vrtStatus.BackColor = vbYellow

        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Eventos_OrcamentosEquipamentos") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let sqlOrcamento = "Select * From Eventos_OrcamentosEquipamentos " & _
                                     "Where Eventos_OrcamentosEquipamentos.FlagExclusao=False and FlagOrcamentoCompleto " & _
                                     " order by ID_OrcamentoEquipamentos"
                  Set rstOrcamento = CreateObject("ADODB.RecordSet")
                  Set rstOrcamento.ActiveConnection = CnnConexao
                      rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  S_ShotCutKeyBaseboard rstOrcamento.AbsolutePosition, rstOrcamento.RecordCount, Me
                  SGradeTitulo

        S_Message "Carregar combos"
                  SCombos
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
        rstOrcamentoEquipamento.Close
        Set rstOrcamentoEquipamento = Nothing

End Sub
Private Sub STermoEntrega(TermoEntrega As Boolean)
On Error Resume Next

         If LabelCodigo.Caption = "" Then
            S_ErroBox "Para gerar o Termo de Entrega, o Pedido precisa ser gravado antes", _
                      "Pedido não gravado.", _
                      "Validação de Campo..."
            Exit Sub
         End If


        'carregar os equipamentos e  num só arquivo
         CnnConexao.Execute "Delete * from Temp_Relatorio"

         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstTempEquipamentos As New ADODB.Recordset
         Dim cmdTempEquipamentos As New ADODB.Command
         Dim quantidade As Double

         Set cmdTempEquipamentos.ActiveConnection = CnnConexao
             cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(LabelCodigo.Caption, EmpresaID), adCmdStoredProc)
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
                                                              "(" & EmpresaID & ", " & LabelCodigo.Caption & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !PATRIMONIO & "', '" & !UnidadeMedida & "', " & Replace(quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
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

        Sleep 3000

       If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
       rstOrcamento.Find "ID_Orcamento = " & LabelCodigo.Caption
       If Not rstOrcamento.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(TermoEntrega, "rptTermoEntrega.rpt", "rptTermoRetira.rpt"))

                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = "{Eventos_OrcamentosEquipamentos.FlagExclusao}=False " & _
                                                                " and {Eventos_OrcamentosEquipamentos.ID_Orcamento} = " & LabelCodigo.Caption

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
        End If
        txtIDCliente.Text = IDAdicaoCliente
        txtCliente.SetFocus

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
                      !ID_Cliente = txtIDCliente.Text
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
        'txtIDCliente.Text = IDAdicao
        comboObra.SetFocus
End Sub

Private Sub vrtIDOrcamento_Change()
           On Error Resume Next

           S_Message "Busca pelo Pedido..."
                   If Trim(txtAutomatico.Text) <> vbNullString Then
                      If Len(Trim(LabelCodigo.Caption)) > 0 Then
                            With rstOrcamento
                                 If .RecordCount > 0 Then .MoveFirst
                                    .Find "ID_OrcamentoEquipamentos = " & LabelCodigo.Caption
                                    If Not .EOF Then SToLoad
                            End With
                      End If
                    End If

        S_EndOFMessage
End Sub
Private Sub EquipamentosTempRelatorio()
         'carregar os equipamentos e num só arquivo
         CnnConexao.Execute "Delete * from Temp_Relatorio"

         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstTempEquipamentos As New ADODB.Recordset
         Dim cmdTempEquipamentos As New ADODB.Command
         Dim quantidade As Double

         Set cmdTempEquipamentos.ActiveConnection = CnnConexao
             cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(LabelCodigo.Caption, EmpresaID), adCmdStoredProc)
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
                                                              "(" & EmpresaID & ", " & LabelCodigo.Caption & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !PATRIMONIO & "', '" & !UnidadeMedida & "', " & Replace(quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ", " & Replace(Replace(!Preco, ".", ""), ",", ".") & ")"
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
End Sub




