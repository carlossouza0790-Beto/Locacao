VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ManutencaoPedidosCompra 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pedidos de Compra"
   ClientHeight    =   8445
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   17565
   Icon            =   "Manutencao_PedidosCompra.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8445
   ScaleWidth      =   17565
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6855
      Left            =   15960
      ScaleHeight     =   6855
      ScaleWidth      =   1575
      TabIndex        =   50
      Top             =   120
      Width           =   1575
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   870
         TabIndex        =   51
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
         Picture         =   "Manutencao_PedidosCompra.frx":3AFA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   870
         TabIndex        =   52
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
         Picture         =   "Manutencao_PedidosCompra.frx":3CD2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   53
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
         Picture         =   "Manutencao_PedidosCompra.frx":3EDB
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   54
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
         Picture         =   "Manutencao_PedidosCompra.frx":40D8
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   55
         ToolTipText     =   "Exclusão do Pedido de Compra"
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
         Picture         =   "Manutencao_PedidosCompra.frx":42E1
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   56
         ToolTipText     =   "Gravar ou Alterar Pedido de Compra"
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
         Picture         =   "Manutencao_PedidosCompra.frx":44C8
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   57
         ToolTipText     =   "Incluir um novo Pedido de Compra"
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
         Picture         =   "Manutencao_PedidosCompra.frx":4653
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   58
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
         Picture         =   "Manutencao_PedidosCompra.frx":47ED
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   59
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
         Picture         =   "Manutencao_PedidosCompra.frx":49F9
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   60
         ToolTipText     =   "Sair do Pedido de Compra"
         Top             =   4800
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
         Picture         =   "Manutencao_PedidosCompra.frx":4BD3
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin VB.Frame FrameCadastroFornecedores 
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
      TabIndex        =   0
      Top             =   8160
      Visible         =   0   'False
      Width           =   10575
      Begin VB.CommandButton butCep 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   3000
         Picture         =   "Manutencao_PedidosCompra.frx":4DC7
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   1560
         Width           =   375
      End
      Begin VB.TextBox txtTelefoneFornecedor 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   20
         TabIndex        =   11
         ToolTipText     =   "Informe Telefone do Cliente"
         Top             =   3000
         Width           =   2775
      End
      Begin VB.TextBox txtCelularFornecedor 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   5595
         MaxLength       =   20
         TabIndex        =   10
         ToolTipText     =   "Informe Celular do Cliente"
         Top             =   3000
         Width           =   2775
      End
      Begin VB.TextBox txtCnpjFornecedor 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   20
         TabIndex        =   9
         ToolTipText     =   "Informe CPF/CNPJ do Cliente"
         Top             =   840
         Width           =   2055
      End
      Begin VB.TextBox txtInscricaoEstadualFornecedor 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6480
         MaxLength       =   20
         TabIndex        =   8
         ToolTipText     =   "Informe RG/IE do Cliente"
         Top             =   840
         Width           =   1935
      End
      Begin VB.TextBox txtNomeFornecedor 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Left            =   1755
         MaxLength       =   80
         TabIndex        =   7
         Tag             =   "C"
         ToolTipText     =   "Informe o Nome do Cliente"
         Top             =   1200
         Width           =   6615
      End
      Begin VB.TextBox txtEnderecoFornecedor 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   100
         TabIndex        =   6
         ToolTipText     =   "Informe o Endereço do Cliente"
         Top             =   1920
         Width           =   6615
      End
      Begin VB.TextBox txtNroFornecedor 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   10
         TabIndex        =   5
         ToolTipText     =   "Informe o número do endereço do Cliente"
         Top             =   1920
         Width           =   735
      End
      Begin VB.TextBox txtComplementoFornecedor 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   4
         ToolTipText     =   "Informe o complemento do Cliente (ex. referência, segundo número, lote, quadra)."
         Top             =   2280
         Width           =   6615
      End
      Begin VB.TextBox txtBairroFornecedor 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1755
         MaxLength       =   50
         TabIndex        =   3
         ToolTipText     =   "Informe o Bairro do Cliente"
         Top             =   2640
         Width           =   2775
      End
      Begin VB.TextBox txtCidadeFornecedor 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   5595
         MaxLength       =   50
         TabIndex        =   2
         ToolTipText     =   "Informe a Cidade do Cliente"
         Top             =   2640
         Width           =   2775
      End
      Begin VB.TextBox txtEstadoFornecedor 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   9435
         MaxLength       =   2
         TabIndex        =   1
         ToolTipText     =   "Informe o Estado do Cliente"
         Top             =   2640
         Width           =   735
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   18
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
         Picture         =   "Manutencao_PedidosCompra.frx":6AC1
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   17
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
         Picture         =   "Manutencao_PedidosCompra.frx":6CB3
         BackColor       =   14215660
      End
      Begin MSMask.MaskEdBox MaskCepFornecedor 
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
         TabIndex        =   28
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
         Left            =   4800
         TabIndex        =   27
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
         TabIndex        =   26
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
         TabIndex        =   25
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
         TabIndex        =   24
         Top             =   1200
         Width           =   630
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         Caption         =   "Cadastro Rápido de Fornecedor"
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
         TabIndex        =   23
         Top             =   240
         Width           =   5655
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
         TabIndex        =   21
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
         TabIndex        =   20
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
         Left            =   4740
         TabIndex        =   19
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
         TabIndex        =   18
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
         TabIndex        =   17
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
         TabIndex        =   16
         Top             =   2640
         Width           =   765
      End
   End
   Begin TabDlg.SSTab SSTabOrdemServico 
      Height          =   8415
      Left            =   0
      TabIndex        =   29
      Top             =   0
      Width           =   15735
      _ExtentX        =   27755
      _ExtentY        =   14843
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BackColor       =   -2147483627
      TabCaption(0)   =   "Pedido de Compra"
      TabPicture(0)   =   "Manutencao_PedidosCompra.frx":6E92
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Financeiro"
      TabPicture(1)   =   "Manutencao_PedidosCompra.frx":6EAE
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame4"
      Tab(1).ControlCount=   1
      Begin VB.Frame Frame4 
         Height          =   7935
         Left            =   -74880
         TabIndex        =   95
         Top             =   360
         Width           =   15495
         Begin VB.CommandButton cmdGerarParcelas 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   8760
            Picture         =   "Manutencao_PedidosCompra.frx":6ECA
            Style           =   1  'Graphical
            TabIndex        =   110
            ToolTipText     =   "Gerar Parcelas"
            Top             =   720
            Width           =   375
         End
         Begin VB.OptionButton OptVencimento 
            Caption         =   "Vencimento  Fixo"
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
            Height          =   255
            Index           =   0
            Left            =   9360
            TabIndex        =   109
            Top             =   840
            Value           =   -1  'True
            Width           =   1935
         End
         Begin VB.OptionButton OptVencimento 
            Caption         =   "Vencimento Variavel"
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
            Height          =   255
            Index           =   1
            Left            =   11280
            TabIndex        =   108
            Top             =   840
            Width           =   2775
         End
         Begin VB.ComboBox ComboReplicar 
            Height          =   315
            Left            =   5880
            Style           =   2  'Dropdown List
            TabIndex        =   105
            Top             =   720
            Width           =   2895
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPagamento 
            Height          =   2415
            Left            =   4650
            TabIndex        =   96
            ToolTipText     =   "Dados da Fatura - Vencimento, Valor"
            Top             =   2760
            Width           =   5325
            _ExtentX        =   9393
            _ExtentY        =   4260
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
            Left            =   5850
            TabIndex        =   97
            ToolTipText     =   "SubGrupo Financeiro"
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
            Left            =   5850
            TabIndex        =   98
            ToolTipText     =   "Inform o Banco para o Financeiro"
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
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   1335
            Index           =   10
            Left            =   5280
            TabIndex        =   102
            ToolTipText     =   "Imprime a Fatura"
            Top             =   5880
            Width           =   3975
            _ExtentX        =   7011
            _ExtentY        =   2355
            Caption         =   "Gerar Financeiro"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Manutencao_PedidosCompra.frx":929C
            BackColor       =   14215660
         End
         Begin SimpleCombo.Combo ComboFormaPagamento 
            Height          =   315
            Left            =   5880
            TabIndex        =   106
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
            Left            =   3600
            TabIndex        =   107
            Top             =   1200
            Width           =   2175
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Numero de Parcelas:"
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
            Left            =   3720
            TabIndex        =   101
            Top             =   720
            Width           =   2040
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
            Left            =   3600
            TabIndex        =   100
            Top             =   1680
            Width           =   2220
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
            Left            =   5130
            TabIndex        =   99
            Top             =   2160
            Width           =   690
         End
      End
      Begin VB.Frame Frame1 
         Height          =   7815
         Left            =   120
         TabIndex        =   30
         Top             =   360
         Width           =   15495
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
            Left            =   8160
            MaxLength       =   6
            TabIndex        =   111
            Top             =   480
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.TextBox vrtCarregaPedido 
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
            Left            =   8640
            MaxLength       =   6
            TabIndex        =   104
            Top             =   480
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.Frame Frame3 
            Caption         =   "TOTAL"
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
            Height          =   855
            Left            =   120
            TabIndex        =   84
            Top             =   6720
            Width           =   12615
            Begin VB.TextBox txtValorDespesas 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               DataField       =   "Cnpj"
               DataSource      =   "datCliente"
               Height          =   300
               Left            =   720
               MaxLength       =   20
               TabIndex        =   89
               ToolTipText     =   "Total de Despesas"
               Top             =   360
               Width           =   2055
            End
            Begin VB.TextBox txtValorDesconto 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               DataField       =   "Cnpj"
               DataSource      =   "datCliente"
               Height          =   300
               Left            =   3000
               MaxLength       =   20
               TabIndex        =   88
               ToolTipText     =   "Total de Desconto"
               Top             =   360
               Width           =   2055
            End
            Begin VB.TextBox txtValorFrete 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               DataField       =   "Cnpj"
               DataSource      =   "datCliente"
               Height          =   300
               Left            =   5280
               MaxLength       =   20
               TabIndex        =   87
               ToolTipText     =   "Valor do Frete"
               Top             =   360
               Width           =   2055
            End
            Begin VB.TextBox txtValorSeguro 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               DataField       =   "Cnpj"
               DataSource      =   "datCliente"
               Height          =   300
               Left            =   7560
               MaxLength       =   20
               TabIndex        =   86
               ToolTipText     =   "Valor do Seguro"
               Top             =   360
               Width           =   2055
            End
            Begin VB.TextBox txtTotalProdutos 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               DataField       =   "Cnpj"
               DataSource      =   "datCliente"
               Height          =   300
               Left            =   9840
               Locked          =   -1  'True
               MaxLength       =   20
               TabIndex        =   85
               ToolTipText     =   "Total de Produtos"
               Top             =   360
               Width           =   2055
            End
            Begin VB.Label LabelFinancas 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               Caption         =   "Despesas"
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
               Left            =   1110
               TabIndex        =   94
               Top             =   120
               Width           =   930
            End
            Begin VB.Label LabelFinancas 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               Caption         =   "Desconto"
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
               Left            =   3630
               TabIndex        =   93
               Top             =   120
               Width           =   930
            End
            Begin VB.Label LabelFinancas 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               Caption         =   "Frete"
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
               Left            =   6075
               TabIndex        =   92
               Top             =   120
               Width           =   525
            End
            Begin VB.Label LabelFinancas 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               Caption         =   "Seguro"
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
               Left            =   7950
               TabIndex        =   91
               Top             =   120
               Width           =   690
            End
            Begin VB.Label LabelFinancas 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               Caption         =   "Total Produtos"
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
               Left            =   9960
               TabIndex        =   90
               Top             =   120
               Width           =   1455
            End
         End
         Begin VB.TextBox txtAprovadoPor 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   8040
            MaxLength       =   20
            TabIndex        =   82
            ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
            Top             =   1440
            Width           =   4815
         End
         Begin VB.Frame Frame2 
            Caption         =   "TOTAL"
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
            Height          =   855
            Left            =   13080
            TabIndex        =   80
            Top             =   6720
            Width           =   2295
            Begin VB.TextBox TxtTotalPedido 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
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
               TabIndex        =   81
               ToolTipText     =   "Total do Pedido"
               Top             =   360
               Width           =   2055
            End
         End
         Begin VB.CommandButton cmdConsultaFornecedores 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   7080
            Picture         =   "Manutencao_PedidosCompra.frx":9485
            Style           =   1  'Graphical
            TabIndex        =   79
            Top             =   1440
            Width           =   375
         End
         Begin VB.Frame Frame7 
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
            Height          =   3735
            Left            =   120
            TabIndex        =   62
            Top             =   2760
            Width           =   15255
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
               TabIndex        =   69
               ToolTipText     =   "Observação"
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
               TabIndex        =   68
               ToolTipText     =   "Observação"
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
               TabIndex        =   67
               ToolTipText     =   "Observação"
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
               TabIndex        =   66
               ToolTipText     =   "Observação"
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
               TabIndex        =   65
               ToolTipText     =   "Observação"
               Top             =   480
               Width           =   855
            End
            Begin VB.CommandButton cmdConsultaPecas 
               Appearance      =   0  'Flat
               Height          =   300
               Left            =   1560
               Picture         =   "Manutencao_PedidosCompra.frx":B17F
               Style           =   1  'Graphical
               TabIndex        =   64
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
               TabIndex        =   63
               ToolTipText     =   "Cliente "
               Top             =   480
               Width           =   6375
            End
            Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPecas 
               Height          =   2655
               Left            =   120
               TabIndex        =   70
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
               TabIndex        =   71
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
               Picture         =   "Manutencao_PedidosCompra.frx":CE79
               BackColor       =   14215660
               ForeColor       =   4210752
            End
            Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
               Height          =   615
               Index           =   13
               Left            =   14280
               TabIndex        =   72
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
               Picture         =   "Manutencao_PedidosCompra.frx":D353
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
               TabIndex        =   78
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
               TabIndex        =   77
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
               TabIndex        =   76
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
               TabIndex        =   75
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
               TabIndex        =   74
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
               TabIndex        =   73
               Top             =   240
               Width           =   600
            End
         End
         Begin VB.TextBox txtFornecedor 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   240
            Locked          =   -1  'True
            TabIndex        =   39
            ToolTipText     =   "Cliente "
            Top             =   1440
            Width           =   6855
         End
         Begin VB.TextBox txtObservacao 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   660
            Left            =   240
            MultiLine       =   -1  'True
            TabIndex        =   38
            ToolTipText     =   "Observação"
            Top             =   2040
            Width           =   15135
         End
         Begin VB.TextBox txtPedidoCompra 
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
            TabIndex        =   37
            Top             =   480
            Width           =   1935
         End
         Begin VB.CommandButton cmdConsultaEquipamento 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   13080
            Picture         =   "Manutencao_PedidosCompra.frx":D7FA
            Style           =   1  'Graphical
            TabIndex        =   36
            Top             =   3600
            Width           =   375
         End
         Begin VB.CommandButton CommandButtonCadaster 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   2
            Left            =   7440
            Picture         =   "Manutencao_PedidosCompra.frx":F4F4
            Style           =   1  'Graphical
            TabIndex        =   35
            ToolTipText     =   "Cadastro Rápido de Clientes"
            Top             =   1440
            Width           =   375
         End
         Begin VB.TextBox txtIDFornecedor 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   7080
            MaxLength       =   150
            TabIndex        =   34
            Top             =   1080
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.Frame FrameFatura 
            Caption         =   "STATUS"
            ForeColor       =   &H00808080&
            Height          =   855
            Left            =   12840
            TabIndex        =   32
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
               TabIndex        =   33
               ToolTipText     =   "Status do Pedido"
               Top             =   360
               Width           =   2055
            End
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
            Left            =   12960
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   31
            ToolTipText     =   "Pedido lançado Por"
            Top             =   1440
            Width           =   2055
         End
         Begin rdActiveDate.ActiveDate actDataEmissao 
            Height          =   315
            Left            =   2385
            TabIndex        =   40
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
            TabIndex        =   41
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
         Begin rdActiveDate.ActiveDate actDataPrevisaoEntrega 
            Height          =   315
            Left            =   6120
            TabIndex        =   42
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
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   975
            Index           =   11
            Left            =   10200
            TabIndex        =   103
            ToolTipText     =   "Atualizar o Estoque"
            Top             =   240
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   1720
            Caption         =   "Gerar Estoque"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Manutencao_PedidosCompra.frx":118C6
            BackColor       =   14215660
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Aprovado Por"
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
            Left            =   8040
            TabIndex        =   83
            Top             =   1200
            Width           =   1320
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Fornecedor:"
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
            TabIndex        =   49
            Top             =   1200
            Width           =   1200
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
            TabIndex        =   48
            Top             =   1800
            Width           =   1170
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
            TabIndex        =   47
            Top             =   360
            Width           =   1590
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
            TabIndex        =   46
            Top             =   360
            Width           =   1665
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
            TabIndex        =   45
            Top             =   360
            Width           =   1320
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Pedido de Compra"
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
            TabIndex        =   44
            Top             =   240
            Width           =   1770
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
            TabIndex        =   43
            Top             =   1200
            Width           =   1185
         End
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   15840
      TabIndex        =   61
      Top             =   7800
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
      Picture         =   "Manutencao_PedidosCompra.frx":11AAF
      BackColor       =   16761024
      ForeColor       =   16764879
   End
End
Attribute VB_Name = "ManutencaoPedidosCompra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rstPedidosCompras As New ADODB.Recordset
Dim rstPedidosComprasItens As New ADODB.Recordset
Dim rstFornecedor As New ADODB.Recordset
Dim rstPecas As New ADODB.Recordset
Dim rstProdutos As New ADODB.Recordset
Dim cmdProdutos As New ADODB.Command
Dim sqlPedidoCompra, sqlPedidoCompraEquipamento, SqlView As String
Dim IDPeca As Long
Dim aDiaFatura() As Integer
Dim CountDetalhes As Integer
Dim Flag As Boolean
Dim FlagFaturado As Boolean
Dim FlagGerouEstoque As Boolean
Dim IncluirFinanceiro As String

Private Sub SCombos()
      S_Message "Carregando SubGrupo"
                  Dim rstCombo As New ADODB.Recordset
                  Dim cmdCombo As New ADODB.Command
                  
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = IIf(EmpresaCNPJ = "35.343.585/0001-27", "SPReturn_GruposESubGrupos_Code", "SPReturn_GruposESubGrupo")
                  Set rstCombo = cmdCombo.Execute(, False, adCmdStoredProc)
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


Private Sub SGradeCondicoesPagamento()
        With MSHFlexGridPagamento
             .Clear: .Rows = 2: .Cols = 3: .Row = 0
             .Col = 0: .ColWidth(0) = 1500: .Text = "Valor": .ColAlignment(0) = flexAlignRightCenter
             .Col = 1: .ColWidth(1) = 2000: .Text = "Data": .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .ColWidth(2) = 1780: .Text = "Semana.": .ColAlignment(2) = flexAlignLeftCenter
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

Private Sub SToNewPeca()
         txtCodigoPeca.Text = vbNullString
         txtPeca.Text = vbNullString
         txtEstoqueAtual.Text = 0
         txtQuantidadePeca.Text = vbNullString
         txtValorUnitarioPeca.Text = vbNullString
         txtValorTotalPeca.Text = vbNullString
         txtCodigoPeca.SetFocus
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
        SCalculoTotalNaGrade
        SToNewPeca
End Sub

Private Sub SCalculoTotalNaGrade()
On Error Resume Next
         txtTotalProdutos.Text = 0
         With MSHFlexGridPecas
                For pContadorLoop = 1 To .Rows - 1
                     If .TextMatrix(pContadorLoop, 1) <> vbNullString Then
                         txtTotalProdutos.Text = txtTotalProdutos.Text + CDbl(.TextMatrix(pContadorLoop, 6))
                     End If
                Next
           End With
           txtTotalProdutos.Text = Format(txtTotalProdutos.Text, cMaskCurrency)
           TxtTotalPedido.Text = Format(CDbl(txtTotalProdutos.Text) + CDbl(txtValorDespesas.Text) + CDbl(txtValorFrete.Text) + CDbl(txtValorSeguro.Text) - CDbl(txtValorDesconto.Text), cMaskCurrency)
           S_EndOFMessage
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
Private Sub STituloFinanceiro()
        With MSHFlexGridPagamento
             .Clear: .Rows = 2: .Cols = 3: .Row = 0
             .Col = 0: .ColWidth(0) = 1700: .Text = "Valor": .ColAlignment(0) = flexAlignRightCenter
             .Col = 1: .ColWidth(1) = 1700: .Text = "Data": .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .ColWidth(2) = 1880: .Text = "Semana.": .ColAlignment(2) = flexAlignLeftCenter
             .Row = 1: .Col = 0
        End With
End Sub
Private Sub SPosicionamento()
         On Error Resume Next
        
          With rstPedidosCompras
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

Private Sub actDataPrevisaoEntrega_GotFocus()
        With actDataPrevisaoEntrega
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataPrevisaoEntrega_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtFornecedor.SetFocus
End Sub

Private Sub actDataPrevisaoEntrega_LostFocus()
         actDataPrevisaoEntrega.BackColor = IniColorLostFocus
End Sub


Private Sub butCep_Click()
        If MaskCepFornecedor.Text <> "_____-___" Then
                F_Cep F_OnlyNumbers(MaskCepFornecedor.Text)
                If CEP_Retorno = "1" Then
                     If Not IsNull(CEP_Rua) Then txtEnderecoFornecedor.Text = CEP_Logradouro
                     If Not IsNull(CEP_Bairro) Then txtBairroFornecedor.Text = CEP_Bairro
                     If Not IsNull(CEP_Cidade) Then txtCidadeFornecedor.Text = CEP_Cidade
                     If Not IsNull(CEP_Estado) Then txtEstadoFornecedor.Text = CEP_Estado
                     txtEnderecoFornecedor.SetFocus
                Else
                     S_ErroBox "CEP não encontrado na base dos Correios.", _
                               "Informe um CEP existente.", _
                               "Validação de CEP"
                     MaskCepFornecedor.SetFocus
                End If
        End If
End Sub

Private Sub cmdConsultaFornecedores_Click()
        With ToolsSensitiveSearchCadastros
                .PassVarWhoForm = Me.Name
                .PassVarWhoField = "Fornecedor"
                .Show
        End With
End Sub

Private Sub cmdConsultaPecas_Click()
        With ToolsSensitiveSearchCadastros
            .PassVarWhoForm = Me.Name
            .PassVarWhoField = "Pecas"
            .Show
        End With
End Sub


Private Sub cmdGerarParcelas_Click()
        Dim NewDateNow As Date
                   
            If Trim(ComboReplicar.Text) = vbNullString Then
                S_ErroBox "Não poderá replicar sem a quantidade de vezes", _
                          "Informe quantas vezes deseja replicar o lançamento.", _
                          "Validação de Campos."
                Exit Sub
             End If
             
             If Trim(TxtTotalPedido.Text) = vbNullString Then
                S_ErroBox "Não pode replicar sem o Valor", _
                          "Informe um Valor válido.", _
                          "Validação de Campos."
                Exit Sub
             End If
             
             STituloFinanceiro
             Dim CountForReplicar As Integer
             Dim Vez1 As Boolean
             Dim NovoValor As Double
             Vez1 = True
             With MSHFlexGridPagamento
                    Let NewDateNow = Date
                    For CountForReplicar = 1 To ComboReplicar.Text
                         .TextMatrix(.Rows - 1, 0) = F_Zero(CStr(CountForReplicar), 5)
                         .TextMatrix(.Rows - 1, 0) = Format(CDbl(TxtTotalPedido.Text) / ComboReplicar.Text, cMaskCurrency)
                         If Vez1 Then
                             .TextMatrix(.Rows - 1, 1) = Date
                             Vez1 = False
                         Else
                           If OptVencimento(0).Value Then
                                .TextMatrix(.Rows - 1, 1) = F_NewMonth(NewDateNow)
                           Else
                                .TextMatrix(.Rows - 1, 1) = CDate(NewDateNow + 30)
                           End If
                         End If
                         .TextMatrix(.Rows - 1, 2) = F_Week(F_NewMonth(NewDateNow), True)
                         Let NewDateNow = .TextMatrix(.Rows - 1, 1)
                         
                         .AddItem vbNullString
                    Next
             End With
             S_FlexColor RGB(223, 220, 220), RGB(255, 255, 255), MSHFlexGridPagamento
             With MSHFlexGridPagamento
                    .Row = 1: .Col = 0: .SetFocus
             End With
End Sub

Private Sub ComboSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboBanco.SetFocus
End Sub

Private Sub CommandButtonCadaster_Click(Index As Integer)
        FrameCadastroFornecedores.Visible = True
        FrameCadastroFornecedores.Top = 820
        StonewFornecedor
        txtCnpjFornecedor.SetFocus
End Sub

Private Sub MaskCepFornecedor_GotFocus()
       With MaskCepFornecedor
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub MaskCepFornecedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEnderecoFornecedor.SetFocus
End Sub

Private Sub MaskCepFornecedor_LostFocus()
         MaskCepFornecedor.BackColor = IniColorLostFocus
End Sub

Private Sub actDataAprovacao_GotFocus()
        With actDataAprovacao
             '.SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataAprovacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actDataPrevisaoEntrega.SetFocus
End Sub

Private Sub actDataAprovacao_LostFocus()
        actDataAprovacao.BackColor = IniColorLostFocus
End Sub

Private Sub actDataEmissao_GotFocus()
        With actDataEmissao
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataEmissao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actDataAprovacao.SetFocus
End Sub

Private Sub actDataEmissao_LostFocus()
        actDataEmissao.BackColor = IniColorLostFocus
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
       
        Select Case Index
               Case 35: SToCancelaPedido
               
               Case 18: FrameCadastroFornecedores.Visible = False: txtFornecedor.SetFocus
               Case 17: FrameCadastroFornecedores.Visible = False: SCadastroFornecedor
               Case 11: SGerarEstoque
               Case 10: SToSave True: SGerarFinanceiro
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
Private Sub SGerarEstoque()
On Error GoTo ErrorGerarEstoque
         If txtPedidoCompra.Text = "" Then Exit Sub
     
         If MsgBox("Deseja realmente Atualizar o Estoque?", _
             vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
             "Pedido de Atualização...") = vbNo Then GoTo GoSToGerarEstoque
        
        CnnConexao.BeginTrans
        With MSHFlexGridPecas
             For CountDetalhes = 1 To .Rows - 1
                        If .TextMatrix(CountDetalhes, 0) <> "" And .TextMatrix(CountDetalhes, 4) <> "" And .TextMatrix(CountDetalhes, 5) <> "" Then
                               SqlView = "Update Cadastro_Peças set " & _
                                                  " EstoqueEntrada = EstoqueEntrada + " & .TextMatrix(CountDetalhes, 4) & ", " & _
                                                  " ID_UltimoFornecedor = " & txtIDFornecedor.Text & ", " & _
                                                  " DataUltimaCompra = '" & actDataEmissao.Text & "', " & _
                                                  " PrecoUltimaCompra = " & Replace(Replace(.TextMatrix(CountDetalhes, 5), ".", ""), ",", ".") & _
                                                  "  Where ID_Peça = " & .TextMatrix(CountDetalhes, 0)
                               CnnConexao.Execute SqlView
                        End If
              Next
       End With
      
       CnnConexao.Execute "Update Manutencao_PedidosCompra set " & _
                               " FlagGerouEstoque = true " & _
                               "  Where ID_PedidoCompra = " & txtPedidoCompra.Text
       mcroundbuttonMenu(11).Enabled = False
       CnnConexao.CommitTrans
       MsgBox "Estoque de Peças atualizado com Sucesso.", vbExclamation, "Validação de Dados"

 
GoSToGerarEstoque:
      Exit Sub

ErrorGerarEstoque:
     MsgBox "Houve um erro ao atualizar o Esstoque de Peças .", vbExclamation, "Validação de Dados"
     CnnConexao.RollbackTrans
End Sub


Private Sub SGerarFinanceiro()
 On Error GoTo ErrorGerarFinanceiro

             If txtPedidoCompra.Text = "" Then Exit Sub
             
             If MsgBox("Deseja realmente Faturar este Pedido?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then Exit Sub
 
             CnnConexao.BeginTrans
             
             Dim SqlViewFinanceiro As String
             Dim rstFinanceiro As New ADODB.Recordset
             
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
                           !ID_Estabelecimento = txtIDFornecedor.Text
                           !ID_TipoDocumento = 9
                           !Documento = txtPedidoCompra.Text
                           !NotaFiscal = txtPedidoCompra.Text
                           !Tipo = 1
                           !ID_SubGrupo = ComboSubGrupo.id
                           !Valor = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0) = vbNullString, 0, CDbl(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)))
                           !DataPrevisao = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
                           !DataVencimento = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
                           !DataPagamento = Null
                           !ID_Banco = ComboBanco.id
                           !ID_FormaPagamento = ComboFormaPagamento.id
                           !ValorPago = 0
                           !Objeto = IIf(txtObservacao.Text = "", Null, txtObservacao.Text)
                           !ID_Pedido = txtPedidoCompra.Text
                           !FlagOperacao = False
                           !FlagStatus = False
                           .Update
                           .Requery
                     End If
                  Next
            End With
            
            'grava os dados do Financeiro
            CnnConexao.Execute "Delete * from Manutencao_PedidosCompraFinanceiro " & _
                               "Where ID_PedidoCompra = " & txtPedidoCompra.Text
            Dim IncluirFinanceiro As String
            For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
                   If MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) <> vbNullString Then
                      Let IncluirFinanceiro = "Insert Into Manutencao_PedidosCompraFinanceiro (ID_PedidoCompra, DataVencimento, Valor, DataCadastro) " & _
                                        "Values " & _
                                        "(" & txtPedidoCompra.Text & ", '" & MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) & "', " & Replace(Replace(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0), ".", ""), ",", ".") & ",'" & Date & "')"
                      CnnConexao.Execute (IncluirFinanceiro)
                      
                     
                   End If
            Next
            
            CnnConexao.Execute "Update Manutencao_PedidosCompra set " & _
                               " FlagFaturado = true " & _
                               ", Status = 'FATURADO' " & _
                               "  Where ID_PedidoCompra = " & txtPedidoCompra.Text
                               
                               
            CnnConexao.CommitTrans
            MsgBox "Financeiro Gerado com Sucesso.", vbExclamation, "Validação de Dados"
            mcroundbuttonMenu(10).Enabled = False
            Exit Sub
ErrorGerarFinanceiro:
        CnnConexao.RollbackTrans
        MsgBox "Houve um erro ao gerar o Financeiro. Informações não gravadas, favor verificar se falta informação na tela.", vbExclamation, "Validação de Dados"
 End Sub


Private Function FPedidoCompra(argString As String) As Boolean
        

          Let Flag = True

          Select Case argString
                 Case "Status"
                    If txtStatus.Text = "FATURADO" Then
                            S_ErroBox "Pedido de Compra Faturado.", _
                                      "Não pode ser mais alterado.", _
                                      "Validação de Campos"
                            Let Flag = False
                      End If
                 Case "DataEmissao"
                       If actDataEmissao.Text = "" Then
                            S_ErroBox "Data de Emissão não foi informado.", _
                                      "É necessário informar a Data de Emissão do Pedido.", _
                                      "Validação de Campos"
                            Let Flag = False
                      End If
                 Case "Fornecedor"
                      If txtIDFornecedor.Text = "" Then
                         S_ErroBox "O Fornecedor não foi informado.", _
                                   "É necessário informar um Fornecedor para o Pedido.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                 Case "Cnpj"
                    If Trim(txtCnpjFornecedor.Text) = vbNullString Then
                       S_ErroBox "O Campo CNPJ não pode ficar Vazio.", _
                                "Este é um campo chave, ou seja, um campo de busca e diferenciação entre registro, por isso é importante o seu preenchimento.", _
                                "Validação de Campo..."
                       Flag = False
                    End If
                   txtCnpjFornecedor.Text = F_OnlyNumbers(txtCnpjFornecedor.Text)
                   If Len(F_OnlyNumbers(txtCnpjFornecedor.Text)) = 11 Then
                          If Not Is_CPF(F_OnlyNumbers(txtCnpjFornecedor.Text)) Then
                             S_ErroBox "O CPF é invalido", _
                                           "Pela conferencia dos numeros que compoem o CPF, não há validação dos digitos.  Verifique erros de digitação", _
                                           "Validação de Campos - CPF..."
                             Flag = False
                          Else
                              If Len(txtCnpjFornecedor.Text) = 11 Then txtCnpjFornecedor.Text = Left(txtCnpjFornecedor.Text, 3) + "." + Mid(txtCnpjFornecedor.Text, 4, 3) + "." + Mid(txtCnpjFornecedor.Text, 7, 3) + "-" + Right(txtCnpjFornecedor.Text, 2)
                          End If
                   Else
                           If Not Is_CNPJ(F_OnlyNumbers(txtCnpjFornecedor.Text)) Then
                              S_ErroBox "O CNPJ é invalido", _
                                        "Pela conferencia dos numeros que compõem o CNPJ, não há validação dos digitos.  Verifique erros de digitação.", _
                                        "Validação de Campos"
                              Flag = False
                           Else
                               If Len(txtCnpjFornecedor.Text) = 14 Then txtCnpjFornecedor.Text = Left(txtCnpjFornecedor.Text, 2) + "." + Mid(txtCnpjFornecedor.Text, 3, 3) + "." + Mid(txtCnpjFornecedor.Text, 6, 3) + "/" + Mid(txtCnpjFornecedor.Text, 9, 4) + "-" + Right(txtCnpjFornecedor.Text, 2)
                           End If
                  End If
                      
          End Select

          If Not Flag Then
             Select Case argString
                    Case "Status":  actDataEmissao.SetFocus
                    Case "DataEmissao": actDataEmissao.SetFocus
                    Case "Fornecedor": txtFornecedor.SetFocus
                    Case "Cnpj": txtCnpjFornecedor.SetFocus
            End Select
          End If

          FPedidoCompra = Flag
          S_EndOFMessage
End Function


Private Sub SToCancelaPedido()
        
        On Error GoTo GoSToExclude
        If Trim(vrtAutomatico.Text) = vbNullString Then
           S_ErroBox "Não existe Pedido carregado no momento.", _
                     "Carregue o Pedido que deseja Cancelar.", _
                     "Cancelar cancelada..."
           GoTo GoSToExclude
        End If
        
        If MsgBox("Deseja realmente Cancelar este Pedido?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

         S_Message "Excluindo registro..."
                   With rstPedidosCompras
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_PedidoCompra=" & txtPedidoCompra.Text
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
                                               "Where ID_Pedido = " & txtPedidoCompra.Text

                           S_Message "Marcando para exclusao todos os itens"
                           'CnnConexao.Execute "Delete * from Manutencao_PedidosCompraEquipamento " & _
                           '                   "Where Manutencao_PedidosCompraEquipamento.ID_PedidoCompra=" & txtPedidoCompra.Text
                                            
                           '       CnnConexao.Execute "Update Manutencao_PedidosCompraEquipamento " & _
                           '                          "Set Manutencao_PedidosCompraEquipamento.FlagExclusao=False " & _
                           '                          "Where Manutencao_PedidosCompraEquipamento.ID_PedidoCompra=" & vrtAutomatico.Text
                                                     
                           '       CnnConexao.Execute "Update Manutencao_PedidosCompraAcessorios " & _
                           '                          "Set Manutencao_PedidosCompraAcessorios.FlagExclusao=False " & _
                           '                          "Where Manutencao_PedidosCompraAcessorios.ID_PedidoCompra=" & vrtAutomatico.Text

                            
                            MsgBox "Cancelamento concluido com sucesso.", vbExclamation, "Cancelamento!"
                                  
                            vrtAutomatico.Text = txtPedidoCompra.Text
                         End If
                    End With

GoSToExclude:
             S_EndOFMessage
End Sub
Private Sub SToExclude()
        On Error GoTo errGoSToExclude
        Dim Flag As Boolean
        
        If Trim(txtPedidoCompra.Text) = vbNullString Then
           S_ErroBox "Sem Pedido de Compra ativo...", _
                     "Para poder excluir é necessário que o Pedido de Compra esteja ativo em tela.", _
                     "Exclusão cancelada..."
           Exit Sub
        End If
        If FlagFaturado Then
               If MsgBox("Esse Pedido de Compra já foi Faturado. Deseja Excluir assim mesmo?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude
        Else
              If MsgBox("Deseja realmente Excluir este Pedido de Compra?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude
        End If
        
       
        'Se o pedido nao gerou Estoque, não precisa recalcular novamente
        
        If FlagGerouEstoque Then
                Set cmdProdutos.ActiveConnection = CnnConexao
                    cmdProdutos.CommandText = "SP_ReturnPedidosCompraItens"
                Set rstProdutos = cmdProdutos.Execute(, txtPedidoCompra.Text, adCmdStoredProc)
                With rstProdutos
                        If .RecordCount > 0 Then
                           .MoveLast: .MoveFirst
                           
                           Do While Not .EOF
                               If !ID_Produto > 0 Then
                                   FAtualizaEstoque !ID_Produto
                               End If
                               .MoveNext
                           Loop
                        End If
                        .Close
                        Set rstProdutos = Nothing
                        Set cmdProdutos = Nothing
                 End With
        End If
        CnnConexao.Execute "Delete * from Manutencao_PedidosCompra Where ID_PedidoCompra = " & txtPedidoCompra.Text
        CnnConexao.Execute "Delete * from Manutencao_PedidosCompraItens Where ID_PedidoCompra = " & txtPedidoCompra.Text
        rstPedidosCompras.Close
        SToNew
        S_Message "Abrindo tabela Produtos..."
                  Set rstPedidosCompras = CreateObject("ADODB.RecordSet")
                  Set rstPedidosCompras.ActiveConnection = CnnConexao
                      rstPedidosCompras.Open sqlPedidoCompra, , adOpenKeyset, adCmdTable

GoSToExclude:
         S_EndOFMessage
        Exit Sub

errGoSToExclude:
        S_EndOFMessage
        MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "PedidoCompras"
             .Show
        End With
     
        S_EndOFMessage
End Sub

Private Sub SToReport()
          Dim WhatReport As String
          
          If txtPedidoCompra.Text = vbNullString Then Exit Sub

          S_Message "Verificando existencia da estrutura do relatório"
                    WhatReport = IniPathStructureReport & "rptPedidoDeCompra.rpt"
                    If Dir(WhatReport) = vbNullString Then
                       S_ErroBox "Não foi localizado o arquivo de Estrutura do relatório no caminho: " & IniPathStructureReport, _
                                 "Vá a configuração do seu sistema na Aba Caminhos, informe quem que pasta estão os relatórios.", _
                                 "Validação de relatório"
                       S_EndOFMessage
                       Exit Sub
                    End If

                    If Val(txtPedidoCompra.Text) = 0 Then
                        S_ErroBox "Nenhum pedido foi escolhido para impressão.", _
                                  "Escolha um pedido para iniciar a impressão.", _
                                  "Validação para impressão."
                                   Exit Sub
                    End If

          S_Message "Procura o  Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(WhatReport)
                    S_ImpPreview

          S_Message "Carregando View do Relatório..."
                    pCrystalReport.RecordSelectionFormula = "{Manutencao_PedidosCompra.FlagExclusao}=False " & _
                                                            " and {Manutencao_PedidosCompra.ID_PedidoCompra} = " & txtPedidoCompra.Text
                    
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
        If F_MoveRegister(rstPedidosCompras, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_MoveRegister(rstPedidosCompras, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
       If F_MoveRegister(rstPedidosCompras, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_MoveRegister(rstPedidosCompras, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Function FFornecedor(argID As Long)

On Error GoTo ErroFornecedor
                    
                    Let SqlView = "Select * from Cadastro_Fornecedor where ID_Fornecedor = " & argID
                    Set rstFornecedor = CreateObject("ADODB.Recordset")
                    Set rstFornecedor.ActiveConnection = CnnConexao
                        rstFornecedor.Open SqlView, , adOpenForwardOnly, adLockReadOnly
                    With rstFornecedor
                        If .RecordCount > 0 Then
                           FFornecedor = IIf(IsNull(!Nome), vbNullString, !Nome)
                        Else
                           FFornecedor = ""
                        End If
                        Set rstFornecedor = Nothing
                End With

ErroFornecedor:
                S_EndOFMessage
End Function
Private Sub SToLoad()
         On Error GoTo errGoSToLoad

         SToNew

         Rem *** CARREGANDO CABEÇA DO ORÇAMENTO ***
         With rstPedidosCompras
                If .RecordCount = 0 Then GoTo GoSToLoad
                        txtPedidoCompra.Text = F_Zero(CStr(!ID_PedidoCompra), 5)
                        vrtAutomatico.Text = !ID_PedidoCompra
                        If Not IsNull(!status) Then txtStatus.Text = !status
                        If Not IsNull(!Elaborado) Then vrtElaborado.Text = !Elaborado
                        If Not IsNull(!DataEmissao) Then actDataEmissao.Text = !DataEmissao
                        If Not IsNull(!DataAprovacao) Then actDataAprovacao.Text = !DataAprovacao
                        If Not IsNull(!DataPrevisaoEntrega) Then actDataPrevisaoEntrega.Text = !DataPrevisaoEntrega
                        If Not IsNull(!ID_Fornecedor) Then txtFornecedor.Text = FFornecedor(!ID_Fornecedor)
                        If Not IsNull(!ID_Fornecedor) Then txtIDFornecedor.Text = !ID_Fornecedor
                        If Not IsNull(!AprovadoPor) Then txtAprovadoPor.Text = !AprovadoPor
                        If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                        
                        If Not IsNull(!TotalDespesas) Then txtValorDespesas.Text = Format(!TotalDespesas, cMaskCurrency)
                        If Not IsNull(!TotalFrete) Then txtValorFrete.Text = Format(!TotalFrete, cMaskCurrency)
                        If Not IsNull(!TotalDesconto) Then txtValorDesconto.Text = Format(!TotalDesconto, cMaskCurrency)
                        If Not IsNull(!TotalSeguro) Then txtValorSeguro.Text = Format(!TotalSeguro, cMaskCurrency)
                        If Not IsNull(!TotalProdutos) Then txtTotalProdutos.Text = Format(!TotalProdutos, cMaskCurrency)
                        If Not IsNull(!TotalDesconto) Then txtValorDesconto.Text = Format(!TotalDesconto, cMaskCurrency)
                        If Not IsNull(!TotalPedido) Then TxtTotalPedido.Text = Format(!TotalPedido, cMaskCurrency)
                        If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                        'If Not IsNull(!NumeroParcelas) Then ComboReplicar.Text = !NumeroParcelas
                        If Not IsNull(!ID_FormaPagamento) Then ComboFormaPagamento.id = !ID_FormaPagamento
                        If Not IsNull(!ID_SubGrupo) Then ComboSubGrupo.id = !ID_SubGrupo
                        If Not IsNull(!ID_Banco) Then ComboBanco.id = !ID_Banco
                        FlagFaturado = !FlagFaturado
                        FlagGerouEstoque = !FlagGerouEstoque
                        If !FlagFaturado Then
                           mcroundbuttonMenu(10).Enabled = False
                           cmdGerarParcelas.Enabled = False
                           ComboReplicar.Enabled = False
                           ComboFormaPagamento.Enabled = False
                           ComboSubGrupo.Enabled = False
                           ComboBanco.Enabled = False
                        Else
                           mcroundbuttonMenu(10).Enabled = True
                           cmdGerarParcelas.Enabled = True
                           ComboReplicar.Enabled = True
                           ComboFormaPagamento.Enabled = True
                           ComboSubGrupo.Enabled = True
                           ComboBanco.Enabled = True
                        End If
                        If !FlagGerouEstoque Then
                           mcroundbuttonMenu(11).Enabled = False
                        Else
                           mcroundbuttonMenu(11).Enabled = True
                        End If
                        
         End With

         Rem *** CARREGANDO ITENS DO PEDIDO ***
         STituloGradePeca
         
         Set cmdProdutos.ActiveConnection = CnnConexao
             cmdProdutos.CommandText = "SP_ReturnPedidosCompraItens"
         Set rstProdutos = cmdProdutos.Execute(, txtPedidoCompra.Text, adCmdStoredProc)
         With rstProdutos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   
                   Do While Not .EOF
                       If !ID_Produto > 0 Then
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 0) = !ID_Produto
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 4) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 5) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 6) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 7) = !ID_PedidoCompraItem
                            S_FlexGridColor MSHFlexGridPecas
                            MSHFlexGridPecas.AddItem vbNullString
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstProdutos = Nothing
                Set cmdProdutos = Nothing
         End With
         
         Rem *** CARREGANDO DADOS DA FINANCEIRO ***
         Dim rstFinanceiroDoPedido As New ADODB.Recordset
         Dim cmdFinanceiroDoPedido As New ADODB.Command
         
         Set cmdFinanceiroDoPedido.ActiveConnection = CnnConexao
             cmdFinanceiroDoPedido.CommandText = "SP_ReturnPedidosCompraFinanceiro"
         Set rstFinanceiroDoPedido = cmdFinanceiroDoPedido.Execute(, txtPedidoCompra.Text, adCmdStoredProc)
         With rstFinanceiroDoPedido
             SGradeCondicoesPagamento
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                         MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 0) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                         MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 1) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                         If Not IsNull(!DataVencimento) Then MSHFlexGridPagamento.TextMatrix(MSHFlexGridPagamento.Rows - 1, 2) = IIf(IsNull(!DataVencimento), vbNullString, F_Week(!DataVencimento, IniToShowExtenseDate))
                         S_FlexGridColor MSHFlexGridPagamento
                         MSHFlexGridPagamento.AddItem vbNullString
                         .MoveNext
                Loop
             End If
             .Close
             Set rstFinanceiroDoPedido = Nothing
             Set cmdFinanceiroDoPedido = Nothing
         End With
         actDataEmissao.SetFocus

GoSToLoad:
         S_EndOFMessage
         Exit Sub

errGoSToLoad:
   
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
                 If Not FPedidoCompra("Fornecedor") Then GoTo GoSToSave
                 If Not FPedidoCompra("DataEmissao") Then GoTo GoSToSave
                 
                 SCalculoTotalNaGrade
                 
                 DataExpirar = DateAdd("d", 5, DataDemo)
                 
                 If Format(DataExpirar, "yyyy/mm/dd") < Format(actDataPrevisaoEntrega.Text, "yyyy/mm/dd") Then
                          MsgBox "Erro ao abrir arquivo de Pedidos. Chame o suporte tecnico.", vbExclamation + vbOKOnly, "Consistencia de Dados"
                          Exit Sub
                 End If

        S_Message "Gravando"
                  With rstPedidosCompras
                       If Trim(txtPedidoCompra.Text) = vbNullString Then
                          .AddNew
                       Else
                          .Find "ID_PedidoCompra=" & txtPedidoCompra.Text
                          If Not .EOF Then
                             If Not Silent Then
                                    If MsgBox("Pedido de Compra já Cadastrado!" & vbCrLf & _
                                       "Deseja realmente ALTERAR ?", _
                                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                       "Pedido de Alteração.") = vbNo Then GoTo GoSToSave
                                    End If
                              End If
                           End If
                           

                           Rem *** GRAVANDO CABEÇA DO ORÇAMENTO ***
                           !ID_Empresa = EmpresaID
                           !ID_Fornecedor = txtIDFornecedor.Text
                           !Elaborado = pUsuarioLogado
                           If Not IsNull(!status) Then txtStatus.Text = !status
                           !DataEmissao = actDataEmissao.Text
                           !DataAprovacao = IIf(actDataAprovacao.Text = "", Null, actDataAprovacao.Text)
                           !DataPrevisaoEntrega = IIf(actDataPrevisaoEntrega.Text = "", Null, actDataPrevisaoEntrega.Text)
                           !ID_Fornecedor = IIf(IsNull(txtIDFornecedor.Text), 0, txtIDFornecedor.Text)
                           !AprovadoPor = IIf(IsNull(txtAprovadoPor.Text), Null, txtAprovadoPor.Text)
                           !Observacao = IIf(IsNull(txtObservacao.Text), Null, txtObservacao.Text)
                           !TotalDespesas = IIf(IsNull(txtValorDespesas.Text), 0, CDbl(txtValorDespesas.Text))
                           !TotalFrete = IIf(IsNull(txtValorFrete.Text), 0, CDbl(txtValorFrete.Text))
                           !TotalDesconto = IIf(IsNull(txtValorDesconto.Text), 0, CDbl(txtValorDesconto.Text))
                           !TotalSeguro = IIf(IsNull(txtValorSeguro.Text), 0, CDbl(txtValorSeguro.Text))
                           !TotalProdutos = IIf(IsNull(txtTotalProdutos.Text), 0, CDbl(txtTotalProdutos.Text))
                           !TotalPedido = IIf(IsNull(TxtTotalPedido.Text), 0, CDbl(TxtTotalPedido.Text))
                           If ComboReplicar.Text = "" Then !NumeroParcelas = ComboReplicar.Text
                           !ID_FormaPagamento = ComboFormaPagamento.id
                           !ID_SubGrupo = ComboSubGrupo.id
                           !ID_Banco = ComboBanco.id
                           If IsNull(!DataCadastro) Then !FlagFaturado = False
                           If IsNull(!DataCadastro) Then !FlagGerouEstoque = False
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                           vrtAutomatico.Text = !ID_PedidoCompra
                       'End If
                     End With

                     Rem *** ITEM DO PEDIDO **************************
                     
                       Dim AxContrato As String
                       S_Message "Gravando os detalhes do Pedido"
                                With MSHFlexGridPecas
                                     For CountDetalhes = 1 To .Rows - 1
                                         
                                         If Trim(.TextMatrix(CountDetalhes, 7)) <> vbNullString Then
                                             If .TextMatrix(CountDetalhes, 0) <> "" Then
                                                    rstPedidosComprasItens.MoveFirst
                                                    rstPedidosComprasItens.Find "ID_PedidoCompraItem = " & .TextMatrix(CountDetalhes, 7)
                                                    If Not rstPedidosComprasItens.EOF Then
                                                         rstPedidosComprasItens!ID_PedidoCompra = vrtAutomatico.Text
                                                         rstPedidosComprasItens!ID_Produto = .TextMatrix(CountDetalhes, 0)
                                                         rstPedidosComprasItens!Codigo = .TextMatrix(CountDetalhes, 1)
                                                         rstPedidosComprasItens!Descricao = IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2))
                                                         rstPedidosComprasItens!quantidade = .TextMatrix(CountDetalhes, 4)
                                                         rstPedidosComprasItens!ValorUnitario = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 5)) = vbNullString, "0", .TextMatrix(CountDetalhes, 5)))
                                                         rstPedidosComprasItens!ValorTotal = CDbl(.TextMatrix(CountDetalhes, 6))
                                                         rstPedidosComprasItens.Update
                                                    End If
                                               End If
                                             
                                         Else
                                         
                                                If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                                     
                                                    
                                                     Let IncluirFatura = "Insert Into Manutencao_PedidosCompraItens (ID_PedidoCompra, ID_Produto, Codigo, Descricao, quantidade, ValorUnitario, ValorTotal, DataCadastro) " & _
                                                                         "Values " & _
                                                                         "(" & vrtAutomatico.Text & ", " & .TextMatrix(CountDetalhes, 0) & ", '" & IIf(Trim(.TextMatrix(CountDetalhes, 1)) = vbNullString, Null, .TextMatrix(CountDetalhes, 1)) & "', '" & IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2)) & "', " & _
                                                                         Replace(Replace(.TextMatrix(CountDetalhes, 4), ".", ""), ",", ".") & ", " & Replace(Replace(.TextMatrix(CountDetalhes, 5), ".", ""), ",", ".") & ", " & Replace(Replace(.TextMatrix(CountDetalhes, 6), ".", ""), ",", ".") & ",'" & Date & "')"
                                                     CnnConexao.Execute (IncluirFatura)
                                               End If
                                                    
                                                     
                                         End If
                                       Next
                                 End With

                       

                         'grava os dados da Fatura
                        CnnConexao.Execute "Delete * from Manutencao_PedidosCompraFinanceiro " & _
                               "Where ID_PedidoCompra = " & vrtAutomatico.Text
                        
                        For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
                               If MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) <> vbNullString Then
                                  Let IncluirFinanceiro = "Insert Into Manutencao_PedidosCompraFinanceiro (ID_PedidoCompra, DataVencimento, Valor, DataCadastro) " & _
                                                    "Values " & _
                                                    "(" & vrtAutomatico.Text & ", '" & MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) & "', " & Replace(Replace(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0), ".", ""), ",", ".") & ",'" & Date & "')"
                                  CnnConexao.Execute (IncluirFinanceiro)
                               End If
                        Next
                                     
                       
                         If Not Silent Then MsgBox "Pedido de Venda Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
'                         rstPedidosCompras.Close
'                         Set rstPedidosCompras = Nothing
'
'                         Set rstPedidosCompras = CreateObject("ADODB.RecordSet")
'                         Set rstPedidosCompras.ActiveConnection = CnnConexao
'                             rstPedidosCompras.Open sqlPedidoCompra, , adOpenKeyset, adCmdTable
                             
                         SToLoad
 
                        
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
   
    S_EndOFMessage
End Sub
Private Sub StonewFornecedor()
        txtCnpjFornecedor.Text = vbNullString
        txtInscricaoEstadualFornecedor.Text = vbNullString
        txtNomeFornecedor.Text = vbNullString
        MaskCepFornecedor.Text = cMaskCepText
        'MaskCepFornecedor.Text = vbNullString
        txtEnderecoFornecedor.Text = vbNullString
        txtNroFornecedor.Text = vbNullString
        txtComplementoFornecedor.Text = vbNullString
        txtBairroFornecedor.Text = vbNullString
        txtCidadeFornecedor.Text = vbNullString
        txtEstadoFornecedor.Text = vbNullString
        txtTelefoneFornecedor.Text = vbNullString
        txtCelularFornecedor.Text = vbNullString
End Sub

Private Sub SToNew()
       
        On Error GoTo errGoSToNew

        Dim Controles As Control
        
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is ActiveDate Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.id = 0
        Next
        actDataEmissao.Text = Date
        txtValorDesconto.Text = 0
        txtValorFrete.Text = 0
        txtValorSeguro.Text = 0
        txtValorDespesas.Text = 0
        txtTotalProdutos.Text = 0
        TxtTotalPedido.Text = 0
        vrtElaborado.Text = NomeUsuario
        txtStatus.Text = "EM DIGITAÇÃO"
        mcroundbuttonMenu(13).Enabled = True
        mcroundbuttonMenu(10).Enabled = True
        mcroundbuttonMenu(11).Enabled = True
        STituloFinanceiro
        STituloGradePeca
        actDataEmissao.SetFocus
        S_EndOFMessage
        Exit Sub

errGoSToNew:
   
    S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub



Private Sub MSHFlexGridPecas_DblClick()
        On Error GoTo ErrorDblClick
        
        Dim xExcluir As String
        If MSHFlexGridPecas.CellForeColor <> vbRed Then
                If txtStatus.Text = "RECEBIDO" Then
                        S_ErroBox "Pedido de Compra recebido não pode ser alterado.", _
                                  "Verifique o Status do Pedido.", _
                                  "Validação de Campo..."
                        Exit Sub
                End If
        End If
        With MSHFlexGridPecas
             .Col = 1
             Let xExcluir = .Text
             .Col = 2
             Let xExcluir = xExcluir & " - " & .Text
             If Len(Trim(.Text)) = 0 Then
                MsgBox "Não há informações nesta linha. Escolha uma linha com dados para exluir.", vbCritical, "Verificação de Dados"
                Exit Sub
             End If
             If MsgBox(xExcluir & vbCrLf & vbCrLf & "Deseja Realmente EXCLUIR este Equipamento da Grade?" & vbCrLf & vbCrLf, vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridPecas
             If vrtAutomatico.Text = "" Then
                    Dim CountDetalhes As Integer
                    With MSHFlexGridPecas
                         For CountDetalhes = 1 To .Cols - 1
                             .TextMatrix(.Row, CountDetalhes) = vbNullString
                         Next
                    End With
             End If
             If .Row > 0 Then
                   CnnConexao.Execute "Delete * from Manutencao_PedidosCompraItens where ID_PedidoCompraItem = " & .TextMatrix(.Row, 7)
                   .RemoveItem .Row
                   .AddItem vbNullString
             End If
            SCalculoTotalNaGrade
               
        End With

GoMSHFlexGridPecas:
                        S_EndOFMessage
ErrorDblClick:
                        S_EndOFMessage
End Sub



Private Sub txtAprovadoPor_GotFocus()
        With txtAprovadoPor
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtAprovadoPor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObservacao.SetFocus
End Sub

Private Sub txtAprovadoPor_LostFocus()
        txtAprovadoPor.BackColor = IniColorLostFocus
End Sub

Private Sub txtBairroFornecedor_GotFocus()
        With txtBairroFornecedor
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtBairroFornecedor_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtCidadeFornecedor.SetFocus
End Sub

Private Sub txtBairroFornecedor_LostFocus()
        txtBairroFornecedor.BackColor = IniColorLostFocus
End Sub



Private Sub vrtAutomatico_Change()
'        With rstPedidosCompras
'             If vrtAutomatico.Text = "" Then Exit Sub
'             If .RecordCount > 0 Then .MoveFirst
'             .Find "ID_PedidoCompra = " & vrtAutomatico.Text
'             If Not .EOF Then
'                  SToLoad
'             Else
'                  SToNew
'             End If
'             actDataEmissao.SetFocus
'        End With
End Sub

Private Sub vrtCarregaPedido_Change()
        With rstPedidosCompras
             If Trim(vrtCarregaPedido.Text) <> vbNullString Then
                    If .RecordCount > 0 Then .MoveFirst
                    .Find "ID_PedidoCompra = " & vrtCarregaPedido.Text
                    If Not .EOF Then
                         SToLoad
                    Else
                         SToNew
                    End If
                    actDataEmissao.SetFocus
              End If
        End With
End Sub

Private Sub txtCelularFornecedor_GotFocus()
         With txtCelularFornecedor
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCelularFornecedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(25).SetFocus
End Sub

Private Sub txtCelularFornecedor_LostFocus()
        txtCelularFornecedor.BackColor = IniColorLostFocus
End Sub

Private Sub txtCidadeFornecedor_GotFocus()
        With txtCidadeFornecedor
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCidadeFornecedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEstadoFornecedor.SetFocus
End Sub

Private Sub txtCidadeFornecedor_LostFocus()
        txtCidadeFornecedor.BackColor = IniColorLostFocus
End Sub


Private Sub txtCnpjFornecedor_GotFocus()
        With txtCnpjFornecedor
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCnpjFornecedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FPedidoCompra("Cnpj") Then
                Dim rstCadastroFornecedor As New ADODB.Recordset
                Dim cmdCadastroFornecedor As New ADODB.Command
                
                Set cmdCadastroFornecedor.ActiveConnection = CnnConexao
                    cmdCadastroFornecedor.CommandText = "SP_ReturnConsisteFornecedor"
                Set rstCadastroFornecedor = cmdCadastroFornecedor.Execute(, txtCnpjFornecedor.Text, adCmdStoredProc)
                If rstCadastroFornecedor.RecordCount > 0 Then
                       S_ErroBox "Já existe um Fornecedor com este CNPJ ou CPF.", _
                                  "Fornecedor já cadastrado.", _
                                  "Validação de Campo..."
                       Exit Sub
                End If
                Set rstCadastroFornecedor = Nothing
                Set cmdCadastroFornecedor = Nothing
                txtInscricaoEstadualFornecedor.SetFocus
           End If
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCnpjFornecedor_LostFocus()
        txtCnpjFornecedor.BackColor = IniColorLostFocus
End Sub


Private Sub txtCodigoPeca_GotFocus()
       With txtCodigoPeca
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigoPeca_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
                   If txtCodigoPeca.Text = "" Then
                            txtValorDespesas.SetFocus
                   Else
                            Let SqlView = "Select * from Cadastro_Peças where Codigo = '" & txtCodigoPeca.Text & "' and FlagExclusao = False"
                            Set rstPecas = CreateObject("ADODB.Recordset")
                            Set rstPecas.ActiveConnection = CnnConexao
                                rstPecas.Open SqlView, , adOpenForwardOnly, adLockReadOnly
                            With rstPecas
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
                                Set rstPecas = Nothing
                        End With
                   End If
        End If
        
End Sub

Private Sub txtCodigoPeca_LostFocus()
        txtCodigoPeca.BackColor = IniColorLostFocus
End Sub

Private Sub txtComplementoFornecedor_GotFocus()
         With txtComplementoFornecedor
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtComplementoFornecedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBairroFornecedor.SetFocus
End Sub

Private Sub txtComplementoFornecedor_LostFocus()
        txtComplementoFornecedor.BackColor = IniColorLostFocus
End Sub


Private Sub txtFornecedor_GotFocus()
        With txtFornecedor
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtFornecedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtAprovadoPor.SetFocus
End Sub

Private Sub txtFornecedor_LostFocus()
        txtFornecedor.BackColor = IniColorLostFocus
End Sub


Private Sub txtObservacao_GotFocus()
        With txtObservacao
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCodigoPeca.SetFocus
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub


Private Sub txtPedidoCompra_GotFocus()
        With txtPedidoCompra
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPedidoCompra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn And txtPedidoCompra.Text <> "" Then
               With rstPedidosCompras
                    If .RecordCount > 0 Then .MoveFirst
                    .Find "ID_PedidoCompra = " & txtPedidoCompra.Text
                    If Not .EOF Then
                         SToLoad
                    Else
                         SToNew
                    End If
                    actDataEmissao.SetFocus
               End With
           End If
        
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


Private Sub txtValorDesconto_GotFocus()
         With txtValorDesconto
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
         End With
       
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
         txtValorDesconto.BackColor = IniColorLostFocus
         SCalculoTotalNaGrade
End Sub

Private Sub txtEnderecoFornecedor_GotFocus()
        With txtEnderecoFornecedor
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEnderecoFornecedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNroFornecedor.SetFocus
End Sub

Private Sub txtEnderecoFornecedor_LostFocus()
         txtEnderecoFornecedor.BackColor = IniColorLostFocus
End Sub

Private Sub txtEstadoFornecedor_GotFocus()
         With txtEstadoFornecedor
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEstadoFornecedor_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtTelefoneFornecedor.SetFocus
End Sub

Private Sub txtEstadoFornecedor_LostFocus()
          txtEstadoFornecedor.BackColor = IniColorLostFocus
End Sub

Private Sub txtInscricaoEstadualFornecedor_GotFocus()
        With txtInscricaoEstadualFornecedor
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtInscricaoEstadualFornecedor_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtNomeFornecedor.SetFocus
End Sub

Private Sub txtInscricaoEstadualFornecedor_LostFocus()
         txtInscricaoEstadualFornecedor.BackColor = IniColorLostFocus
End Sub

Private Sub txtNomeFornecedor_GotFocus()
        With txtNomeFornecedor
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         
End Sub

Private Sub txtNomeFornecedor_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then MaskCepFornecedor.SetFocus
End Sub

Private Sub txtNomeFornecedor_LostFocus()
          txtNomeFornecedor.BackColor = IniColorLostFocus
End Sub

Private Sub txtNroFornecedor_GotFocus()
        With txtNroFornecedor
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
         
End Sub

Private Sub txtNroFornecedor_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtComplementoFornecedor.SetFocus
End Sub

Private Sub txtNroFornecedor_LostFocus()
        txtNroFornecedor.BackColor = IniColorLostFocus
End Sub

Private Sub txtTelefoneFornecedor_GotFocus()
        With txtTelefoneFornecedor
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTelefoneFornecedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCelularFornecedor.SetFocus
End Sub

Private Sub txtTelefoneFornecedor_LostFocus()
        txtTelefoneFornecedor.BackColor = IniColorLostFocus
End Sub


Private Sub txtValorDespesas_GotFocus()
        With txtValorDespesas
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorDespesas_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              
              txtValorDesconto.SetFocus
         ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
         End If
End Sub

Private Sub txtValorDespesas_LostFocus()
        txtValorDespesas.BackColor = IniColorLostFocus
        If txtValorDespesas.Text = "" Then txtValorDespesas.Text = 0
        txtValorDespesas.Text = Format(txtValorDespesas.Text, cMaskCurrency)
        SCalculoTotalNaGrade
End Sub

Private Sub txtValorFrete_GotFocus()
        With txtValorFrete
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorFrete_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
              txtValorSeguro.SetFocus
         ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
         End If
End Sub

Private Sub txtValorFrete_LostFocus()
        txtValorFrete.BackColor = IniColorLostFocus
        If Len(Trim(txtValorFrete.Text)) = 0 Then txtValorFrete.Text = 0
        txtValorFrete.Text = Format(txtValorFrete.Text, cMaskCurrency)
        SCalculoTotalNaGrade
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: SToReport
               Case vbKeyF5: SToSearch
               Case vbKeyF6: SToExclude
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
                  Me.Left = (HBSLoc.Width - Me.Width) / 2
                  Me.Top = 60
                  Me.Caption = "Pedidos de Compra."
                  S_BackColor Me
                  Show
                  SSTabOrdemServico.Tab = 0
                  txtPedidoCompra.BackColor = RGB(192, 223, 239)
                  vrtElaborado.BackColor = RGB(192, 223, 239)
                  mcroundbuttonMenu(11).BackColor = RGB(0, 206, 209)
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Manutencao_PedidosCompra") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlView = "Select * From Manutencao_PedidosCompra " & _
                                        "Where FlagExclusao=False " & _
                                        "order by ID_PedidoCompra"

        S_Message "Abrindo o arquivo de Pedidos..."
                  Set rstPedidosCompras = CreateObject("ADODB.RecordSet")
                  Set rstPedidosCompras.ActiveConnection = CnnConexao
                      rstPedidosCompras.Open SqlView, , adOpenKeyset, adCmdTable

                  Let SqlView = "Select * From Manutencao_PedidosCompraItens " & _
                                        "Where FlagExclusao=False " & _
                                        "order by ID_PedidoCompra"

                  Set rstPedidosComprasItens = CreateObject("ADODB.RecordSet")
                  Set rstPedidosComprasItens.ActiveConnection = CnnConexao
                      rstPedidosComprasItens.Open SqlView, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  S_ShotCutKeyBaseboard rstPedidosCompras.AbsolutePosition, rstPedidosCompras.RecordCount, Me
                  STituloGradePeca
                  STituloFinanceiro
                   
                  Dim CountForParcelas As Integer
                  For CountForParcelas = 1 To 60
                      ComboReplicar.AddItem F_Zero(CStr(CountForParcelas), 2)
                  Next
        S_Message "Carregar combos"
                  SCombos
                  SToNew
                  
        S_Message "Posicionamento de registro..."
                  SPosicionamento

                  actDataEmissao.SetFocus
       
errGoForm_Load:
        S_EndOFMessage
          Exit Sub
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next

        rstPedidosCompras.Close
        Set rstPedidosCompras = Nothing
End Sub

'Private Sub SIntegrandoAoFinanceiro()
'
'          'se este pedido gerou uma receita, será excluida e lançada novamente
'          'CnnConexao.Execute "Delete * from Financeiro_Financas Where ID_Pedido = " & vrtAutomatico.Text
'
'            Dim SqlViewFinanceiro As String
'            Dim rstFinanceiro As New ADODB.Recordset
'            Dim CountDetalhes As Integer
'
'
'
'                      Let SqlViewFinanceiro = "Select * From Financeiro_Financas " & _
'                                              "Where Financeiro_Financas.FlagOperacao= True " & _
'                                              "Order by Financeiro_Financas.ID_Financas"
'                     Set rstFinanceiro = CreateObject("ADODB.RecordSet")
'                     Set rstFinanceiro.ActiveConnection = CnnConexao
'                     rstFinanceiro.Open SqlViewFinanceiro, , adOpenKeyset, adCmdTable
'                     With rstFinanceiro
'                          For CountDetalhes = 1 To MSHFlexGridPagamento.Rows - 1
'                              If Trim(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
'                                    .AddNew
'                                    !ID_Empresa = EmpresaID
'                                    !DataCadastro = Date
'                                    !ID_Estabelecimento = ComboFornecedor.id
'                                    !ID_TipoDocumento = 9
'                                    !Documento = IIf(axUltimaFatura = 0, Null, axUltimaFatura)
'                                    !NotaFiscal = IIf(axUltimaFatura = 0, Null, axUltimaFatura)
'                                    !Tipo = IIf(TipoGerarFatura = vbNullString, "1", Trim(TipoGerarFatura))
'                                    !ID_SubGrupo = ComboSubGrupo.id
'                                    !Valor = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0) = vbNullString, 0, CDbl(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 0)))
'                                    !DataPrevisao = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
'                                    !DataVencimento = IIf(MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1) = vbNullString, Null, MSHFlexGridPagamento.TextMatrix(CountDetalhes, 1))
'                                    !DataPagamento = Null
'                                    !ID_Banco = ComboBanco.id
'                                    !ValorPago = 0
'                                    !ID_Pedido = vrtAutomatico.Text
'                                    !FlagOperacao = True
'                                    !FlagStatus = False
'                                    .Update
'                                    .Requery
'                              End If
'                           Next
'                     End With
'
'End Sub

Private Sub txtValorSeguro_GotFocus()
         With txtValorSeguro
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtValorSeguro_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
                If Len(Trim(txtValorSeguro.Text)) > 0 Then txtValorSeguro.Text = Format(txtValorSeguro.Text, cMaskCurrency)
         ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
         End If
End Sub

Private Sub txtValorSeguro_LostFocus()
        txtValorSeguro.BackColor = IniColorLostFocus
        If Len(Trim(txtValorSeguro.Text)) = 0 Then txtValorSeguro.Text = 0
        txtValorSeguro.Text = Format(txtValorSeguro.Text, cMaskCurrency)
        SCalculoTotalNaGrade
End Sub


Private Sub SCadastroFornecedor()
        Dim rstCadastroFornecedor As New ADODB.Recordset
        Dim IDAdicaoFornecedor As Integer
        
        If Trim(txtCnpjFornecedor.Text) <> vbNullString And Trim(txtNomeFornecedor.Text) <> vbNullString Then
               rstCadastroFornecedor.Open "Select * From Cadastro_Fornecedor Where ((Cadastro_Fornecedor.FlagExclusao)=False)", CnnConexao, adOpenKeyset, adCmdTable
               With rstCadastroFornecedor
                      .AddNew
                      !ID_Empresa = EmpresaID
                      !CNPJ = IIf(Trim(txtCnpjFornecedor.Text) = vbNullString, Null, txtCnpjFornecedor.Text)
                      !InscricaoEstadual = IIf(Trim(txtInscricaoEstadualFornecedor.Text) = vbNullString, Null, txtInscricaoEstadualFornecedor.Text)
                      !Nome = IIf(Trim(txtNomeFornecedor.Text) = vbNullString, Null, txtNomeFornecedor.Text)
                      !Fantasia = IIf(Trim(txtNomeFornecedor.Text) = vbNullString, Null, Left(txtNomeFornecedor.Text, 20))
                      !cep = IIf(Trim(MaskCepFornecedor.Text) = vbNullString, Null, MaskCepFornecedor.Text)
                      !Endereco = IIf(Trim(txtEnderecoFornecedor.Text) = vbNullString, Null, txtEnderecoFornecedor.Text)
                      !numero = IIf(Trim(txtNroFornecedor.Text) = vbNullString, Null, txtNroFornecedor.Text)
                      !Complemento = IIf(Trim(txtComplementoFornecedor.Text) = vbNullString, Null, txtComplementoFornecedor.Text)
                      !Bairro = IIf(txtBairroFornecedor.Text = vbNullString, Null, txtBairroFornecedor.Text)
                      !Cidade = IIf(txtCidadeFornecedor.Text = vbNullString, Null, txtCidadeFornecedor.Text)
                      !Estado = IIf(Trim(txtEstadoFornecedor.Text) = vbNullString, Null, txtEstadoFornecedor.Text)
                      !Telefone1 = IIf(Trim(txtTelefoneFornecedor.Text) = vbNullString, Null, txtTelefoneFornecedor.Text)
                      !Celular = IIf(Trim(txtCelularFornecedor.Text) = vbNullString, Null, txtCelularFornecedor.Text)
                      .Update
                      .Requery
                      IDAdicaoFornecedor = CnnConexao.Execute("Select max(ID_Fornecedor) From Cadastro_Fornecedor")(0).Value
                      rstCadastroFornecedor.Close
                      Set rstCadastroFornecedor = Nothing
               End With
               txtIDFornecedor.Text = IDAdicaoFornecedor
               txtFornecedor.Text = txtNomeFornecedor.Text
        End If
        
        txtFornecedor.SetFocus
End Sub


Private Sub vrtIDOrcamento_Change()
           On Error Resume Next

           S_Message "Busca pelo Pedido..."
                   If Trim(vrtAutomatico.Text) <> vbNullString Then
                      If Len(Trim(vrtAutomatico.Text)) > 0 Then
                            With rstPedidosCompras
                                 If .RecordCount > 0 Then .MoveFirst
                                    .Find "ID_PedidoCompra=" & vrtAutomatico.Text
                                    If Not .EOF Then SToLoad
                            End With
                      End If
                    End If

        S_EndOFMessage
End Sub


Private Sub txtValorTotalPeca_GotFocus()
         With txtValorTotalPeca
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorTotalPeca_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then StoInsertPeca
End Sub

Private Sub txtValorTotalPeca_LostFocus()
        txtValorTotalPeca.BackColor = IniColorLostFocus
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


