VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form VendasDevolucaoParcialEquipamentos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Devolução Parcial de Equipamentos"
   ClientHeight    =   8700
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   13770
   Icon            =   "Vendas_DevolucaoParcialEquipamentos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8700
   ScaleWidth      =   13770
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameEfetivarDevolucao 
      Height          =   8775
      Left            =   0
      TabIndex        =   59
      Top             =   8520
      Visible         =   0   'False
      Width           =   13815
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   12
         Left            =   8160
         TabIndex        =   60
         ToolTipText     =   "Sair da Efetivação"
         Top             =   3120
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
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
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":0C9A
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   13
         Left            =   2400
         TabIndex        =   61
         ToolTipText     =   "Confirma Substituição"
         Top             =   3120
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "Efetivar Devolução"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":0E8C
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   1680
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":106B
         Top             =   5760
         Width           =   480
      End
      Begin VB.Label labOrcamento 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Depois de Efetivada. A Substituição, não pode ser mais alterada"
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
         Height          =   960
         Index           =   1
         Left            =   3120
         TabIndex        =   63
         Top             =   5880
         Width           =   6885
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Efetivar Devolução Parcial"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   600
         Index           =   0
         Left            =   3720
         TabIndex        =   62
         Top             =   1080
         Width           =   6045
      End
   End
   Begin rdActiveDate.ActiveDate ActDataDevolucaoAcessorio 
      Height          =   315
      Left            =   240
      TabIndex        =   55
      ToolTipText     =   "Data da Devolução"
      Top             =   7080
      Visible         =   0   'False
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
   Begin rdActiveDate.ActiveDate ActDataDevolucaoEquipamento 
      Height          =   315
      Left            =   240
      TabIndex        =   54
      ToolTipText     =   "Data da Devolução"
      Top             =   5040
      Visible         =   0   'False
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
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   12120
      ScaleHeight     =   5655
      ScaleWidth      =   1455
      TabIndex        =   35
      Top             =   960
      Width           =   1455
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   840
         TabIndex        =   36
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
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":1375
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   840
         TabIndex        =   37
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
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":154D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   38
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Recibo    "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":1756
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   39
         ToolTipText     =   "Pesquisa Pedidos"
         Top             =   2040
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
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":1953
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   40
         ToolTipText     =   "Excluir o Pedido"
         Top             =   5640
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Excluir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":1B5C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   41
         ToolTipText     =   "Gravar ou Alterar um Pedido"
         Top             =   2760
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Salvar     "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":1E76
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   42
         ToolTipText     =   "Limpar os campos para uma  nova  Ordem de Serviço."
         Top             =   3600
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Novo     "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":2001
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   43
         ToolTipText     =   "Sair do Pedido"
         Top             =   5040
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Sair        "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":21E6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   44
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
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":23DA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   45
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
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":25E6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   10
         Left            =   0
         TabIndex        =   46
         ToolTipText     =   "Enviar  Ordem de Serviço. via e-mail."
         Top             =   5640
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
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":27C0
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   11
         Left            =   0
         TabIndex        =   56
         ToolTipText     =   "Efetivar Substituição"
         Top             =   4320
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Efetivar    "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":309A
         BackColor       =   14215660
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
      Left            =   0
      MaxLength       =   20
      TabIndex        =   34
      Top             =   7320
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   2895
      Left            =   120
      TabIndex        =   7
      Top             =   960
      Width           =   9375
      Begin VB.CommandButton cmdSearch 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   0
         Left            =   3120
         TabIndex        =   65
         ToolTipText     =   "Pesquisar Contrato por Patrimônio"
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox txtCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         Locked          =   -1  'True
         MaxLength       =   100
         TabIndex        =   52
         Top             =   960
         Width           =   7695
      End
      Begin VB.TextBox txtSubContrato 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   2685
         MaxLength       =   20
         TabIndex        =   20
         ToolTipText     =   "Versão do Contrato"
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox txtVencimentoLocacao 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   7725
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   19
         Top             =   600
         Width           =   1455
      End
      Begin VB.TextBox txtDiasContrato 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   4845
         MaxLength       =   20
         TabIndex        =   18
         ToolTipText     =   "Dias para"
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox txtContrato 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         MaxLength       =   20
         TabIndex        =   17
         ToolTipText     =   "Numero do Contrato"
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtInicioContrato 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   16
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox txtEstado 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8565
         MaxLength       =   2
         TabIndex        =   15
         Tag             =   "C"
         Top             =   1680
         Width           =   615
      End
      Begin VB.TextBox txtCidade 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   4860
         MaxLength       =   50
         TabIndex        =   14
         Tag             =   "C"
         Top             =   1680
         Width           =   3255
      End
      Begin VB.TextBox txtEndereço 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1485
         MaxLength       =   100
         TabIndex        =   13
         Tag             =   "C"
         Top             =   1320
         Width           =   7695
      End
      Begin VB.TextBox txtBairro 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1485
         MaxLength       =   50
         TabIndex        =   12
         Tag             =   "C"
         Top             =   1680
         Width           =   2415
      End
      Begin VB.TextBox vrtIDRequisicao 
         BackColor       =   &H000000C0&
         BorderStyle     =   0  'None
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
         Height          =   540
         Left            =   9480
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   11
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox txtObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         Locked          =   -1  'True
         MaxLength       =   100
         TabIndex        =   10
         Top             =   2040
         Width           =   7695
      End
      Begin VB.TextBox txtObservacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         MaxLength       =   100
         TabIndex        =   9
         Top             =   2400
         Width           =   7695
      End
      Begin VB.TextBox txtSituacao 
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
         Left            =   7725
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   8
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   240
         Width           =   1455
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
         Left            =   6165
         TabIndex        =   33
         Top             =   600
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
         Left            =   4245
         TabIndex        =   32
         Top             =   600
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
         Left            =   765
         TabIndex        =   31
         Top             =   600
         Width           =   615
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
         Left            =   420
         TabIndex        =   30
         Top             =   240
         Width           =   960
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
         Left            =   8220
         TabIndex        =   29
         Top             =   1680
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
         Left            =   4020
         TabIndex        =   28
         Top             =   1680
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
         Left            =   735
         TabIndex        =   27
         Top             =   1680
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
         Left            =   375
         TabIndex        =   26
         Top             =   1320
         Width           =   1005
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
         Left            =   615
         TabIndex        =   25
         Top             =   960
         Width           =   765
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Nro Requisição:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   600
         Index           =   6
         Left            =   9240
         TabIndex        =   24
         Top             =   240
         Width           =   1575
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
         Left            =   825
         TabIndex        =   23
         Top             =   2040
         Width           =   555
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
         Index           =   5
         Left            =   840
         TabIndex        =   22
         Top             =   2400
         Width           =   540
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Situação:"
         BeginProperty Font 
            Name            =   "Verdana"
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
         Left            =   6600
         TabIndex        =   21
         Top             =   240
         Width           =   960
      End
   End
   Begin VB.Frame Frame2 
      Height          =   2895
      Left            =   9600
      TabIndex        =   1
      Top             =   960
      Width           =   2295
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
         TabIndex        =   57
         ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
         Top             =   2400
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
         ForeColor       =   &H00404040&
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   2
         ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
         Top             =   1800
         Width           =   2055
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Status"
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
         Index           =   9
         Left            =   855
         TabIndex        =   58
         Top             =   2160
         Width           =   675
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Elaborado:"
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
         Index           =   13
         Left            =   600
         TabIndex        =   6
         Top             =   1440
         Width           =   1185
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Devolução Nº:"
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
         Index           =   1
         Left            =   120
         TabIndex        =   5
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
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   120
         TabIndex        =   4
         ToolTipText     =   "Número do Orçamento."
         Top             =   480
         Width           =   2055
      End
      Begin VB.Label LabelData 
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
         ForeColor       =   &H00404040&
         Height          =   195
         Left            =   120
         TabIndex        =   3
         ToolTipText     =   "Data atual do orçamento."
         Top             =   960
         Width           =   2070
      End
   End
   Begin VB.TextBox txtIDOrçamento 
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
      Left            =   3720
      MaxLength       =   20
      TabIndex        =   0
      Top             =   1200
      Visible         =   0   'False
      Width           =   975
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid 
      Height          =   1575
      Left            =   120
      TabIndex        =   47
      ToolTipText     =   "Grade de Equipamentos.  Informe a quantidade devolvida."
      Top             =   4320
      Width           =   11820
      _ExtentX        =   20849
      _ExtentY        =   2778
      _Version        =   393216
      FixedCols       =   0
      BackColorFixed  =   8421504
      ForeColorFixed  =   8421504
      BackColorSel    =   16777215
      GridColorFixed  =   4210752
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
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   48
      Top             =   0
      Width           =   13770
      _ExtentX        =   24289
      _ExtentY        =   1614
      BackColor       =   14737632
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontDescription {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColorDescription=   4210752
      Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":3279
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridAcessorios 
      Height          =   1455
      Left            =   120
      TabIndex        =   51
      ToolTipText     =   "Grade de Acessórios. Informe a quantidade devolvida."
      Top             =   6360
      Width           =   11820
      _ExtentX        =   20849
      _ExtentY        =   2566
      _Version        =   393216
      FixedCols       =   0
      BackColorFixed  =   8421504
      ForeColorFixed  =   8421504
      BackColorSel    =   16777215
      GridColorFixed  =   4210752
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
   Begin rdActiveDate.ActiveDate actDataInicioContrato 
      Height          =   315
      Left            =   0
      TabIndex        =   53
      ToolTipText     =   "Data de Inicio do Contrato"
      Top             =   0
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
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   11760
      TabIndex        =   64
      Top             =   8040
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
      Picture         =   "Vendas_DevolucaoParcialEquipamentos.frx":3295
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Label LabelOrcamento 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Devolução Parcial de Acessórios"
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
      Index           =   8
      Left            =   0
      TabIndex        =   50
      Top             =   6000
      Width           =   11280
   End
   Begin VB.Label LabelOrcamento 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Devolução Parcial de Equipamentos"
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
      Left            =   0
      TabIndex        =   49
      Top             =   3960
      Width           =   11280
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   14880
      Y1              =   7920
      Y2              =   7920
   End
End
Attribute VB_Name = "VendasDevolucaoParcialEquipamentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rstDevolucoesParciais As New ADODB.Recordset
Dim rstDevolucoesParciaisItens As New ADODB.Recordset
Dim sqlDevolucoesParciaisItens As String
Dim CountLine As Long
Dim IDCliente As Long
Dim IDObra As Long
Dim IDOrcamento As Long
Dim rstDadosContrato As New ADODB.Recordset
Dim cmdDadosContrato As New ADODB.Command
Private Sub ExportarDevolucao()
    
  
    On Error GoTo ErrorExport
    
    Dim Obj As MSXML2.XMLHTTP60
    Set Obj = New MSXML2.XMLHTTP60
    Dim url, response, Exportar As String
    Dim contentType As String
    Dim resposta As String
    Dim Retorno As Boolean
   

    Exportar = Exportar & LabelCodigo.Caption & ";"
    Exportar = Exportar & EmpresaID & ";"
    Exportar = Exportar & IDCliente & ";"
    Exportar = Exportar & IDObra & ";"
    Exportar = Exportar & txtSituacao.Text & ";"
    Exportar = Exportar & LabelData.Caption & ";"
    Exportar = Exportar & ";"
    Exportar = Exportar & txtDiasContrato.Text & ";"
    Exportar = Exportar & LabelData.Caption & ";"
    Exportar = Exportar & txtContrato.Text & ";"
    Exportar = Exportar & txtSubContrato.Text & ";"
    Exportar = Exportar & "0.00; 0.00;0.00; 0.00;0.00;"
    Exportar = Exportar & LabelData.Caption & ";"
    Exportar = Exportar & "0;"
    Exportar = Exportar & ";"
    Exportar = Exportar & txtObservacao.Text & ";"
    Exportar = Exportar & 4
    
    url = UrlMobile & "table=tab_pedido&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&pedido[]="
    url = url & Exportar
    contentType = "text/plain;charset=utf-8"
    Obj.Open "GET", url
    Obj.setRequestHeader "Content-Type", contentType
    Obj.send
    resposta = Obj.responseText
    'MsgBox resposta
    S_RegistraLogErros 0, "Exportando Devolução Parcil de Equipamentos", resposta

        
    Exportar = vbNullString
    
    Dim rstEquipamentosExportar As New ADODB.Recordset
    Dim cmdEquipamentosExportar As New ADODB.Command
         
    Set cmdEquipamentosExportar.ActiveConnection = CnnConexao
        cmdEquipamentosExportar.CommandText = "SPVendas_ReturnDevolucaoEquipamentosItens"
    Set rstEquipamentosExportar = cmdEquipamentosExportar.Execute(, vrtIDRequisicao.Text, adCmdStoredProc)
    With rstEquipamentosExportar
         If .RecordCount > 0 Then
            .MoveLast: .MoveFirst
            Do While Not .EOF
                     If !ID_Equipamento > 0 Then
                            Exportar = Exportar & EmpresaID & ";"
                            Exportar = Exportar & IDOrcamento & ";"
                            Exportar = Exportar & !Codigo & ";"
                            Exportar = Exportar & !Descricao & ";"
                            Exportar = Exportar & !PATRIMONIO & ";"
                            Exportar = Exportar & ";"
                            Exportar = Exportar & AjustaNum(!quantidade, 2) & ";"
                            Exportar = Exportar & "0.00; 0.00; 0.00;"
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
        cmdAcessoriosExportar.CommandText = "SPVendas_ReturnDevolucaoAcessoriosItens"
    Set rstAcessoriosExportar = cmdAcessoriosExportar.Execute(, vrtIDRequisicao.Text, adCmdStoredProc)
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
    S_RegistraLogErros 0, "Exportando Devolução", resposta

ErrorExport:
     S_EndOFMessage
End Sub

Private Sub SDadosContrato()
        If txtContrato.Text = vbNullString Then
            S_ErroBox "Informe o numero do contrato.", _
                      "Informe os campos obrigatorios.", _
                      "Consistência de Dados"
            Exit Sub
         End If
         
         Rem *** CARREGANDO DADOS DO CONTRATO ***
         
         Set cmdDadosContrato.ActiveConnection = CnnConexao
             cmdDadosContrato.CommandText = "SPVendas_ReturnDadosContrato"
         Set rstDadosContrato = cmdDadosContrato.Execute(, txtContrato.Text, adCmdStoredProc)
         With rstDadosContrato
                If .RecordCount > 0 Then
                    txtIDOrçamento.Text = IIf(IsNull(!ID_Orcamento), vbNullString, !ID_Orcamento)
                    txtSubContrato.Text = IIf(IsNull(!subcontrato), vbNullString, !subcontrato)
                    txtSituacao.Text = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                    txtInicioContrato.Text = IIf(IsNull(!DataInicioContrato), vbNullString, !DataInicioContrato)
                    txtDiasContrato.Text = IIf(IsNull(!DiasContrato), vbNullString, !DiasContrato)
                    txtVencimentoLocacao.Text = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
                    txtCliente.Text = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                    IDCliente = IIf(IsNull(!ID_Cliente), vbNullString, !ID_Cliente)
                    IDObra = IIf(IsNull(!ID_Obra), vbNullString, !ID_Obra)
                    txtEndereço.Text = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                    txtBairro.Text = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                    txtCidade.Text = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                    txtEstado.Text = IIf(IsNull(!Estado), vbNullString, !Estado)
                    txtObra.Text = IIf(IsNull(!Obra), vbNullString, !Obra)
                Else
                     S_ErroBox "Contrato não encontrado.", _
                               "Informe numero de contrato existente.", _
                               "Consistência de Dados"
                      Exit Sub
                
                End If
         End With
         S_EndOFMessage
End Sub

Private Sub SEquipamentosContrato()
 
         If txtContrato.Text = vbNullString Or txtSubContrato.Text = vbNullString Then
            S_ErroBox "Informe o numero do contrato e do sub contrato.", _
                      "Informe os campos obrigatorios.", _
                      "Consistência de Dados"
            Exit Sub
         End If
         
         Rem *** CARREGANDO EQUIPAMENTOS DO CONTRATO ***
         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command
         Dim QtdeDevolvida As Integer
         
         Set cmdEquipamentos.ActiveConnection = CnnConexao
             cmdEquipamentos.CommandText = "SPVendas_ReturnEquipamentosContrato"
         Set rstEquipamentos = cmdEquipamentos.Execute(, txtContrato.Text & "/" & txtSubContrato.Text, adCmdStoredProc)
         With rstEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   If !Situacao = "ENCERRADO" Then
                       S_ErroBox "Contrato já encerrado.", _
                                "Informe numero de contrato aberto.", _
                                "Consistência de Dados"
                       Exit Sub
                   End If
                   SGradeTitulo
                   Do While Not .EOF
                            QtdeDevolvida = 0
                            If Not IsNull(!QuantidadeDevolvida) Then QtdeDevolvida = !QuantidadeDevolvida
                            If Not IsNull(!ID_Equipamento) And !quantidade - QtdeDevolvida > 0 Then
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Equipamento
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!UnidadeMedida), vbNullString, !UnidadeMedida)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!quantidade), 1, !quantidade - !QuantidadeDevolvida)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 8) = !ID_OrcamentoEquipamento
                                    MSHFlexGrid.AddItem vbNullString
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGrid
         
         
           Rem *** CARREGANDO ACESSÓRIOS DO CONTRATO ***
         Dim rstAcessorios As New ADODB.Recordset
         Dim CmdAcessorios As New ADODB.Command
         
         Set CmdAcessorios.ActiveConnection = CnnConexao
             CmdAcessorios.CommandText = "SPVendas_ReturnAcessoriosContrato"
         Set rstAcessorios = CmdAcessorios.Execute(, txtContrato.Text & "/" & txtSubContrato.Text, adCmdStoredProc)
         With rstAcessorios
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            QtdeDevolvida = 0
                            If Not IsNull(!QuantidadeDevolvida) Then QtdeDevolvida = !QuantidadeDevolvida
                            If Not IsNull(!ID_Acessorio) And !quantidade - QtdeDevolvida > 0 Then
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 0) = !ID_Acessorio
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 4) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 7) = IIf(IsNull(!ID_OrcamentoAcessorio), vbNullString, !ID_OrcamentoAcessorio)
                                    MSHFlexGridAcessorios.AddItem vbNullString
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridAcessorios

End Sub

Private Sub SPosicionamento()
         On Error Resume Next
        
          With rstDevolucoesParciais
               .Requery
                If .RecordCount > 0 Then
                    Select Case IniRegisterPositioning
                           Case Is = 0
                                If .RecordCount > 0 Then .MoveLast: .MoveFirst
                                SToLoad txtIDOrçamento.Text
                           Case Is = 1
                                If .RecordCount > 0 Then .MoveFirst: .MoveLast
                                SToLoad txtIDOrçamento.Text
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

          Let Busca = InputBox("Informe o número da Requisição que deseja localizar.", "Busca pelo Número da Requisição.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              With rstDevolucoesParciais
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "ID_DevolucaoParcial =" & Busca
                     If Not .EOF Then
                        SToLoad CDbl(Busca)
                     Else
                         S_ErroBox "Nenhuma Substituição Parcial foi encontrada com o número pedido.", _
                                   "Refaça a busca ou chame relatórios e verique se existe a Substituição Parcial que procura.", _
                                   "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                       "O que foi informado não é número de orçamento.", _
                       "Busca cancelada..."
         End If
        S_EndOFMessage
End Sub
Private Sub ActDataDevolucaoAcessorio_GotFocus()
        With ActDataDevolucaoAcessorio
                 .BackColor = IniColorGoFocus
        End With

End Sub

Private Sub ActDataDevolucaoAcessorio_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               With MSHFlexGridAcessorios
                           .TextMatrix(.Row, 6) = ActDataDevolucaoAcessorio.Text
                            ActDataDevolucaoAcessorio.Visible = False
                           .Col = 6: .SetFocus
                End With
         End If

End Sub

Private Sub ActDataDevolucaoEquipamento_GotFocus()
        With ActDataDevolucaoEquipamento
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActDataDevolucaoEquipamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               With MSHFlexGrid
                           .TextMatrix(.Row, 7) = ActDataDevolucaoEquipamento.Text
                            ActDataDevolucaoEquipamento.Visible = False
                           .Col = 7: .SetFocus
                End With
         End If
End Sub

Private Sub ActDataDevolucaoEquipamento_LostFocus()
        ActDataDevolucaoEquipamento.BackColor = IniColorLostFocus
End Sub

Private Sub cmdSearch_Click(Index As Integer)
        With ToolsSensitiveSearchCadastros
            .PassVarWhoForm = Me.Name
            .PassVarWhoField = "Patrimonio"
            .Show
        End With
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 13: SEfetivarDevolucao
               Case 12: FrameEfetivarDevolucao.Visible = False
               Case 11:
                       If Val(LabelCodigo.Caption) = 0 Then
                           S_ErroBox "Salve a Devolução Parcial primeiro.", "Para efetivar a Devolução é necessário Salvar a Devolução", "Consistência de Dados"
                           Exit Sub
                       Else
                            FrameEfetivarDevolucao.Visible = True: FrameEfetivarDevolucao.Top = 0
                       End If
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave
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



Private Sub SLastLine(aGrade As MSHFlexGrid)
        On Error GoTo errSLastLine
        Let CountLine = 0
        aGrade.SetFocus
errSLastLine:
           S_EndOFMessage
End Sub

Private Sub SGradeTitulo()
        S_Message "Cria o cabecalho..."
                  With MSHFlexGrid
                       .Clear: .Rows = 2: .Cols = 9: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Código": .ColWidth(1) = 1330: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Descrição": .ColWidth(2) = 4300: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Patrimonio": .ColWidth(3) = 1250: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Unid.": .ColWidth(4) = 680: .ColAlignment(4) = flexAlignLeftCenter
                       .Col = 5: .Text = "Qtde em Obra": .ColWidth(5) = 1600: .ColAlignment(5) = flexAlignRightCenter
                       .Col = 6: .Text = "Qtde Dev.": .ColWidth(6) = 1200: .ColAlignment(6) = flexAlignRightCenter
                       .Col = 7: .Text = "Data": .ColWidth(7) = 1400: .ColAlignment(7) = flexAlignLeftCenter
                       .Col = 8: .Text = "ID_OrcamentoEquipamento": .ColWidth(8) = 0
                       .Row = 1: .Col = 2
                   End With
                   
                     With MSHFlexGridAcessorios
                        .Clear: .Rows = 2: .Cols = 8: .Row = 0
                        .Col = 0: .ColWidth(0) = 0
                        .Col = 1: .Text = "Código": .ColWidth(1) = 1550: .ColAlignment(1) = flexAlignLeftCenter
                        .Col = 2: .Text = "Descrição": .ColWidth(2) = 5500: .ColAlignment(2) = flexAlignLeftCenter
                        .Col = 3: .Text = "Unid": .ColWidth(3) = 730: .ColAlignment(3) = flexAlignLeftCenter
                        .Col = 4: .Text = "Qtde": .ColWidth(4) = 1100: .ColAlignment(4) = flexAlignRightBottom
                        .Col = 5: .Text = "Qtde. Dev.": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignRightBottom
                        .Col = 6: .Text = "Data": .ColWidth(6) = 1400: .ColAlignment(6) = flexAlignLeftCenter
                        .Col = 7: .Text = "ID_OrcamentoAcessorio": .ColWidth(7) = 0
                        .Row = 1: .Col = 2
                    End With
                   S_EndOFMessage
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoParameters = "Vendas_DevolucoesParciais|ID_DevolucaoParcial/Contrato/Cliente|ID_DevolucaoParcial/Contrato/Cliente|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .PassVarWhoSql = "SP_ReturnDevolucoesParciais"
             .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub SToReport()
          Dim WhatReport As String

          S_Message "Verificando existencia da estrutura do relatório"
                    WhatReport = IniPathStructureReport & "rptDevolucaoParcial.rpt"
                    If Dir(WhatReport) = vbNullString Then
                       S_ErroBox "Não foi localizado o arquivo de Estrutura do relatório no caminho: " & IniPathStructureReport, _
                                 "Vá a configuração do seu sistema na Aba Caminhos, informe quem que pasta estão os relatórios.", _
                                 "Validação de relatório"
                       S_EndOFMessage
                       Exit Sub
                    End If

          S_Message "Existe pedido ativo"
                    If Val(vrtIDRequisicao.Text) = 0 Then
                        S_ErroBox "Nenhum pedido foi escolhido para impressão.", _
                                  "Escolha um pedido para iniciar a impressão.", _
                                  "Validação para impressão."
                                   Exit Sub
                    End If
            
        
        'carregar os equipamentos e acessorios num só arquivo
        
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstTempEquipamentos As New ADODB.Recordset
         Dim cmdTempEquipamentos As New ADODB.Command
         Dim quantidade As Double
         
         Set cmdTempEquipamentos.ActiveConnection = CnnConexao
             cmdTempEquipamentos.CommandText = "SPVendas_ReturnDevolucaoEquipamentosItens"
         Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, vrtIDRequisicao.Text, adCmdStoredProc)
         With rstTempEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                             CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, ID_Cliente, Codigo, Descricao, Patrimonio, Unidade, Quantidade) " & _
                                                "Values " & _
                                                "(" & EmpresaID & ", " & vrtIDRequisicao.Text & ", " & IDCliente & " ,'" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !PATRIMONIO & "', '" & !Unidade & "', " & Replace(!QuantidadeDevolvida, ",", ".") & ")"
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
             cmdTempAcessorios.CommandText = "SPVendas_ReturnDevolucaoAcessoriosItens"
         Set rstTempAcessorios = cmdTempAcessorios.Execute(, vrtIDRequisicao.Text, adCmdStoredProc)
         With rstTempAcessorios
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Do While Not .EOF
                         CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, ID_Cliente, Codigo, Descricao, Unidade, Quantidade) " & _
                                                "Values " & _
                                                "(" & EmpresaID & ", " & vrtIDRequisicao.Text & ", " & IDCliente & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Unidade & "', " & Replace(!QuantidadeDevolvida, ",", ".") & ")"
                        .MoveNext
                 Loop
              End If
              .Requery
              .Close
              Set rstTempAcessorios = Nothing
              Set cmdTempAcessorios = Nothing
         End With
         
         
       If rstDevolucoesParciais.RecordCount > 0 Then rstDevolucoesParciais.MoveFirst
       rstDevolucoesParciais.Find "ID_DevolucaoParcial = " & vrtIDRequisicao.Text
       If Not rstDevolucoesParciais.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptDevolucaoParcial.rpt")

                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = "{Vendas_DevolucoesParciais.FlagExclusao}=False " & _
                                                                " and {Vendas_DevolucoesParciais.ID_DevolucaoParcial} = " & vrtIDRequisicao.Text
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

Private Sub SToLastRegister()
        If F_MoveRegister(rstDevolucoesParciais, MOVE_LAST, Me) Then SToLoad rstDevolucoesParciais!ID_DevolucaoParcial
End Sub

Private Sub SToNextRegister()
        If F_MoveRegister(rstDevolucoesParciais, MOVE_NEXT, Me) Then SToLoad rstDevolucoesParciais!ID_DevolucaoParcial
End Sub

Private Sub SToPreviousRegister()
       If F_MoveRegister(rstDevolucoesParciais, MOVE_PREVIOUS, Me) Then SToLoad rstDevolucoesParciais!ID_DevolucaoParcial
End Sub

Private Sub SToFirstRegister()
        If F_MoveRegister(rstDevolucoesParciais, MOVE_FIRST, Me) Then SToLoad rstDevolucoesParciais!ID_DevolucaoParcial
End Sub

Private Sub SToLoad(argID As Long)
        On Error GoTo errGoSToLoad
        SToNew

        With rstDevolucoesParciais
                LabelCodigo.Caption = F_Zero(CStr(rstDevolucoesParciais!ID_DevolucaoParcial), 5)
                IDOrcamento = rstDevolucoesParciais!ID_Orcamento
                vrtIDRequisicao.Text = rstDevolucoesParciais!ID_DevolucaoParcial
                txtContrato.Text = IIf(IsNull(!Contrato), Null, !Contrato)
                txtSubContrato.Text = IIf(IsNull(!subcontrato), Null, !subcontrato)
                LabelData.Caption = IIf(IsNull(!DataCadastro), Null, !DataCadastro)
                txtObservacao.Text = IIf(IsNull(!Observacao), Null, !Observacao)
                vrtElaborado.Text = IIf(IsNull(!Elaborado), Null, !Elaborado)
                vrtStatus.Text = IIf(!FlagDevolucaoEfetivada, "EFETIVADA", "NÃO EFETIVADA")
                mcroundbuttonMenu(11).Enabled = Not !FlagDevolucaoEfetivada
        End With
        SDadosContrato
        
        
        Rem *** CARREGANDO ITENS DA DEVOLUÇÃO PARCIAL ***
        Dim rstEquipamentos As New ADODB.Recordset
        Dim cmdEquipamentos As New ADODB.Command
         
        Set cmdEquipamentos.ActiveConnection = CnnConexao
            cmdEquipamentos.CommandText = "SPVendas_ReturnDevolucaoEquipamentosItens"
        Set rstEquipamentos = cmdEquipamentos.Execute(, argID, adCmdStoredProc)
        With rstEquipamentos
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                SGradeTitulo
                Do While Not .EOF
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Equipamento
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!quantidade), 0, !quantidade)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = IIf(IsNull(!QuantidadeDevolvida), 0, !QuantidadeDevolvida)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 7) = IIf(IsNull(!DataDevolucao), Null, !DataDevolucao)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 8) = !ID_Orcamento
                         MSHFlexGrid.AddItem vbNullString
                         .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
        End With
        S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGrid
       
        Rem *** CARREGANDO ACESSORIOS DA DEVOLUÇÃO PARCIAL ***
        Dim rstAcessorios As New ADODB.Recordset
        Dim CmdAcessorios As New ADODB.Command
         
        Set CmdAcessorios.ActiveConnection = CnnConexao
            CmdAcessorios.CommandText = "SPVendas_ReturnDevolucaoAcessoriosItens"
        Set rstAcessorios = CmdAcessorios.Execute(, argID, adCmdStoredProc)
        With rstAcessorios
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 0) = !ID_Acessorio
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 4) = IIf(IsNull(!quantidade), 0, !quantidade)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 5) = IIf(IsNull(!QuantidadeDevolvida), 0, !QuantidadeDevolvida)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 6) = IIf(IsNull(!DataDevolucao), Null, !DataDevolucao)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 7) = !ID_OrcamentoAcessorios
                         MSHFlexGridAcessorios.AddItem vbNullString
                         .MoveNext
                   Loop
                End If
                .Close
                Set rstAcessorios = Nothing
                Set CmdAcessorios = Nothing
        End With
        S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridAcessorios
        MSHFlexGrid.Row = 1
        MSHFlexGrid.Col = 5
        MSHFlexGrid.SetFocus

errGoSToLoad:
    S_EndOFMessage
End Sub

Private Sub SToSave()
        On Error GoTo GoSToSave
        
        Dim IDRequisicao As Long
        Dim CountDetalhes As Integer
        Dim xContaDetalhe As Integer
        Dim TemItemDevolvido As Boolean
        
        If Trim(vrtIDRequisicao.Text) <> vbNullString Then
             MsgBox "Devoluções parciais não podem ser alteradas!", vbExclamation + vbOKOnly, "Atualização de Dados"
             Exit Sub
        End If
        TemItemDevolvido = False
        For CountDetalhes = 1 To MSHFlexGrid.Rows - 1
            If Trim(MSHFlexGrid.TextMatrix(CountDetalhes, 6)) <> vbNullString Then
                         If Trim(MSHFlexGrid.TextMatrix(CountDetalhes, 6)) > 0 Then TemItemDevolvido = True
            End If
        Next
        
        For CountDetalhes = 1 To MSHFlexGridAcessorios.Rows - 1
            If Trim(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5)) <> vbNullString Then
                If Trim(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5)) > 0 Then TemItemDevolvido = True
            End If
        Next
        
        If Not TemItemDevolvido Then
             MsgBox "Não há quantidades devolvidas nesta Devolução." & vbCrLf & "A quantidade devolvida deve ser no minimo 1", vbExclamation + vbOKOnly, "Consistencia de Dados"
             Exit Sub
        End If
                         
        
        If MsgBox("Verifique se as informações estão corretas pois a Requisição não pode ser alterada.", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Gravação...") = vbNo Then GoTo GoSToSave

        S_Message "Gravando"
                  With rstDevolucoesParciais
                       If Trim(vrtIDRequisicao.Text) = vbNullString Then
                          .AddNew
                          !ID_Empresa = EmpresaID
                          !ID_Cliente = IDCliente
                          !ID_Orcamento = IIf(IsNull(txtIDOrçamento.Text), vbNullString, txtIDOrçamento.Text)
                          !Contrato = IIf(IsNull(txtContrato.Text), vbNullString, txtContrato.Text)
                          !subcontrato = IIf(IsNull(txtSubContrato.Text), vbNullString, txtSubContrato.Text)
                          !Elaborado = pUsuarioLogado
                          !Observacao = IIf(IsNull(txtObservacao.Text), vbNullString, txtObservacao.Text)
                          !FlagDevolucaoEfetivada = False
                          If IsNull(!DataCadastro) Then !DataCadastro = Date
                          .Update
                          Let IDRequisicao = !ID_DevolucaoParcial
                       End If
                   End With

                   Rem *** EQUIPAMENTOS DEVOLVIDOS **************************
                   S_Message "Gravando os detalhes da Requisicao"
                            Dim cmdInsetItens As New ADODB.Command
                            Dim parInsetItens As New ADODB.Parameter
                            Dim Unidade As String
                             
                            With cmdInsetItens
                                 Set .ActiveConnection = CnnConexao
                                 For CountDetalhes = 1 To MSHFlexGrid.Rows - 1
                                    If Trim(MSHFlexGrid.TextMatrix(CountDetalhes, 6)) <> vbNullString Then
                                       If Trim(MSHFlexGrid.TextMatrix(CountDetalhes, 6)) > 0 Then
                                               Unidade = "PC"
                                               If Len(Trim(MSHFlexGrid.TextMatrix(CountDetalhes, 4))) > 0 Then Unidade = MSHFlexGrid.TextMatrix(CountDetalhes, 4)
                                               
                                                CnnConexao.Execute "Insert Into Vendas_DevolucoeParciaisItens (ID_Empresa, ID_DevolucaoParcial, ID_Orcamento, ID_Equipamento, Codigo, Descricao, Patrimonio, Unidade, Quantidade, QuantidadeDevolvida, DataDevolucao, DataCadastro) " & _
                                                             "Values " & _
                                                             "(" & EmpresaID & ", " & IDRequisicao & ", " & MSHFlexGrid.TextMatrix(CountDetalhes, 8) & ", " & MSHFlexGrid.TextMatrix(CountDetalhes, 0) & ", '" & MSHFlexGrid.TextMatrix(CountDetalhes, 1) & "', '" & F_ChangerAccent(MSHFlexGrid.TextMatrix(CountDetalhes, 2)) & "','" & F_ChangerAccent(MSHFlexGrid.TextMatrix(CountDetalhes, 3)) & "', '" & _
                                                                 Unidade & "'," & MSHFlexGrid.TextMatrix(CountDetalhes, 5) & "," & MSHFlexGrid.TextMatrix(CountDetalhes, 6) & ",'" & MSHFlexGrid.TextMatrix(CountDetalhes, 7) & "','" & Date & "')"
                                                                                
'                                                CnnConexao.Execute "Update Vendas_OrcamentosEquipamento set FlagDevolvido = True " & _
'                                                                   ", QuantidadeDevolvida = QuantidadeDevolvida + " & MSHFlexGrid.TextMatrix(CountDetalhes, 6) & _
'                                                                   ", DataDevolucao = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 7) & "'" & _
'                                                                   "  Where ID_OrcamentoEquipamento = " & MSHFlexGrid.TextMatrix(CountDetalhes, 8)
'
'
'                                                'Se Devolveu tudo libera o Patrimonio
'                                                If MSHFlexGrid.TextMatrix(CountDetalhes, 5) = MSHFlexGrid.TextMatrix(CountDetalhes, 6) Then
'                                                    CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = Null , " & _
'                                                                       " ID_Pedido = Null , " & _
'                                                                       " ID_Obra = Null , " & _
'                                                                       " Contrato = Null " & _
'                                                                       " Where ID_Produto = " & MSHFlexGrid.TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 3) & "'"
                                                
                                                
                                                'End If
                                       End If
                                    End If
                                 Next
                                 Set cmdInsetItens = Nothing
                                 Set parInsetItens = Nothing
                            End With
                             
                   Rem *** ACESSORIOS DEVOLVIDOS **************************
                   S_Message "Gravando os Acessorios "
                            Dim cmdInsertAcessorios As New ADODB.Command
                            Dim parInsertAcessorios As New ADODB.Parameter
                             
                            With cmdInsertAcessorios
                                 Set .ActiveConnection = CnnConexao
                                 For CountDetalhes = 1 To MSHFlexGridAcessorios.Rows - 1
                                    If Trim(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5)) <> vbNullString Then
                                        If Trim(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5)) > 0 Then
                                                CnnConexao.Execute "Insert Into Vendas_DevolucoesParciaisAcessorios (ID_Empresa, ID_DevolucaoParcial, ID_OrcamentoAcessorios, ID_Acessorio, Codigo, Descricao, Unidade, Quantidade, QuantidadeDevolvida, DataDevolucao, DataCadastro) " & _
                                                             "Values " & _
                                                             "(" & EmpresaID & ", " & IDRequisicao & ", " & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 7) & ", " & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 0) & ", '" & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 1) & "', '" & F_ChangerAccent(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 2)) & "','" & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 3) & "', " & _
                                                                 MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 4) & ", " & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5) & ",'" & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 6) & "','" & Date & "')"
                                                                                
                                                CnnConexao.Execute "Update Vendas_OrcamentosAcessorios set FlagDevolvido = True " & _
                                                                   ", QuantidadeDevolvida = QuantidadeDevolvida + " & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5) & _
                                                                   ", DataDevolucao = '" & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 6) & "'" & _
                                                                   "  Where ID_OrcamentoAcessorio = " & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 7)
                                        End If
                                    End If
                                 Next
                                 Set cmdInsertAcessorios = Nothing
                                 Set parInsertAcessorios = Nothing
                            End With
                            
                            txtAutomatico.Text = IDRequisicao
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
        FrameEfetivarDevolucao.Visible = False
        SGradeTitulo
        txtContrato.SetFocus
        
errGoSToNew:
    S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub MSHFlexGrid_Click()
        S_ToMarkActiveCell MSHFlexGrid.Col, MSHFlexGrid.Row, MSHFlexGrid
        With MSHFlexGrid
                 Select Case .Col
                          Case 7
                            ActDataDevolucaoEquipamento.Visible = True
                            ActDataDevolucaoEquipamento.Text = Date
                            ActDataDevolucaoEquipamento.Top = .Top + (.CellTop - 10)
                            ActDataDevolucaoEquipamento.Left = .Left + (.CellLeft - 30)
                            ActDataDevolucaoEquipamento.Height = (.CellHeight)
                            ActDataDevolucaoEquipamento.Width = .CellWidth
                            ActDataDevolucaoEquipamento.SetFocus
                 End Select
          End With
End Sub

Private Sub MSHFlexGrid_KeyPress(KeyAscii As Integer)
         
          On Error GoTo errMshfDetalhesKeyPress

          Dim QuantidadeXValor As Currency
          Dim Cmd As New ADODB.Command

          With MSHFlexGrid
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 6 'Quantidade Devolvida
                                         If Trim(.Text) = vbNullString Then
                                            With MSHFlexGrid
                                                 .Row = 1: .Col = 6
                                                 .SetFocus
                                            End With
                                         ElseIf CDbl(.Text) > CDbl(.TextMatrix(.Row, 5)) Then
                                                S_ErroBox "Esta sendo devolvido uma quantidade superior a contratada.", _
                                                          "Devolva somente quantidade igual ou menor que a contratada.", _
                                                          "Validação de campos."
                                                .Col = 6
                                                .SetFocus
                                         Else
                                           ' If .Rows > .Row Then .Row = .Row + 1
                                         End If
                                         .Col = 7
                                         ActDataDevolucaoEquipamento.Visible = True
                                         ActDataDevolucaoEquipamento.Top = .Top + (.CellTop - 10)
                                         ActDataDevolucaoEquipamento.Left = .Left + (.CellLeft - 30)
                                         ActDataDevolucaoEquipamento.Height = (.CellHeight)
                                         ActDataDevolucaoEquipamento.Width = .CellWidth
                                         ActDataDevolucaoEquipamento.Text = Date
                                         ActDataDevolucaoEquipamento.SetFocus
                                    Case 7
                                         
                                    
                                    End Select
                        Case vbKeyBack
                             If .Col = 6 Then
                                If Trim(.Text) <> vbNullString Then
                                   S_ToMarkActiveCell .Col, .Row, MSHFlexGrid
                                   .Text = Left(.Text, Len(.Text) - 1)
                                End If
                             End If
                        Case Else
                             If .Col = 6 Then
                                If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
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



Private Sub MSHFlexGridAcessorios_Click()
        S_ToMarkActiveCell MSHFlexGridAcessorios.Col, MSHFlexGridAcessorios.Row, MSHFlexGridAcessorios
        With MSHFlexGridAcessorios
                 Select Case .Col
                          Case 6
                                    ActDataDevolucaoAcessorio.Visible = True
                                    ActDataDevolucaoAcessorio.Top = .Top + (.CellTop - 10)
                                    ActDataDevolucaoAcessorio.Left = .Left + (.CellLeft - 30)
                                    ActDataDevolucaoAcessorio.Height = (.CellHeight)
                                    ActDataDevolucaoAcessorio.Width = .CellWidth
                                    ActDataDevolucaoAcessorio.Text = Date
                                    ActDataDevolucaoAcessorio.SetFocus
                               
                 End Select
          End With
End Sub

Private Sub MSHFlexGridAcessorios_KeyPress(KeyAscii As Integer)
      
         On Error GoTo errMshfAcessoriosKeyPress

          With MSHFlexGridAcessorios
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 5 'Quantidade Devolvida
                                         If Trim(.Text) = vbNullString Then
                                            With MSHFlexGridAcessorios
                                                 .Row = 1: .Col = 5
                                                 .SetFocus
                                            End With
                                         ElseIf CDbl(.Text) > CDbl(.TextMatrix(.Row, 5)) Then
                                                S_ErroBox "Esta sendo devolvido uma quantidade superior a contratada.", _
                                                          "Devolva somente quantidade igual ou menor que a contratada.", _
                                                          "Validação de campos."
                                                .Col = 5
                                                .SetFocus
                                         Else
                                            'If .Rows > .Row Then .Row = .Row + 1
                                         End If
                                         .Col = 6
                                         ActDataDevolucaoAcessorio.Visible = True
                                         ActDataDevolucaoAcessorio.Top = .Top + (.CellTop - 10)
                                         ActDataDevolucaoAcessorio.Left = .Left + (.CellLeft - 30)
                                         ActDataDevolucaoAcessorio.Height = (.CellHeight)
                                         ActDataDevolucaoAcessorio.Width = .CellWidth
                                         ActDataDevolucaoAcessorio.Text = Date
                                         ActDataDevolucaoAcessorio.SetFocus

                                     Case 6
                                         
                                         
                                    End Select
                                    
                        Case vbKeyBack
                             If .Col = 5 Then
                                If Trim(.Text) <> vbNullString Then
                                   S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                   .Text = Left(.Text, Len(.Text) - 1)
                                End If
                             End If
                        Case Else
                             If .Col = 5 Then
                                If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                             End If
                 End Select
            End With
            Exit Sub

errMshfAcessoriosKeyPress:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro na celula.  Verifique.", _
                      "Validação de Digitação."
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Busca pelo orçamento..."
                   If Trim(txtAutomatico.Text) <> vbNullString Then
                      With rstDevolucoesParciais
                           If .RecordCount > 0 Then .MoveFirst
                              .Find "ID_DevolucaoParcial=" & txtAutomatico.Text
                              If Not .EOF Then SToLoad !ID_DevolucaoParcial
                      End With
                    End If

        S_EndOFMessage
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

        S_Message "Acionando Janela de Requisicao..."
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  Me.Left = (HBSLoc.Width - Me.Width) / 2
                  Me.Top = 60
                  S_Windows Me, "Devolução Parcial de Equipamentos", "Devolução.", True, True
                  vrtIDRequisicao.BackColor = RGB(192, 223, 239)
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_DevolucoesParciais") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Vendas_DevolucoeParciaisItens") Then GoTo GoF_ResearchTables
                 

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlView = "Select * From Vendas_DevolucoesParciais " & _
                                     "Where (((Vendas_DevolucoesParciais.FlagExclusao)=False) and ((Vendas_DevolucoesParciais.ID_Empresa)=" & EmpresaID & "))"

                  Let sqlDevolucoesParciaisItens = "Select * From Vendas_DevolucoeParciaisItens " & _
                                                   "Where (((Vendas_DevolucoeParciaisItens.FlagExclusao)=False) and ((Vendas_DevolucoeParciaisItens.ID_Empresa)=" & EmpresaID & "))"

        S_Message "Abrindo o arquivo de Orçamentos..."
                  Set rstDevolucoesParciais = CreateObject("ADODB.RecordSet")
                  Set rstDevolucoesParciais.ActiveConnection = CnnConexao
                  rstDevolucoesParciais.Open SqlView, , adOpenKeyset, adCmdTable

        S_Message "Abrindo o arquivo de Orçamentos Equipamentos..."
                  Set rstDevolucoesParciaisItens = CreateObject("ADODB.RecordSet")
                  Set rstDevolucoesParciaisItens.ActiveConnection = CnnConexao
                  rstDevolucoesParciaisItens.Open sqlDevolucoesParciaisItens, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  S_ShotCutKeyBaseboard rstDevolucoesParciais.AbsolutePosition, rstDevolucoesParciais.RecordCount, Me
                  SGradeTitulo
                  vrtElaborado = pUsuarioLogado
                  txtContrato.SetFocus

errGoForm_Load:
        S_EndOFMessage
        Exit Sub
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstDevolucoesParciais.Close
        Set rstDevolucoesParciais = Nothing
        rstDevolucoesParciaisItens.Close
        Set rstDevolucoesParciaisItens = Nothing
End Sub

Private Sub txtContrato_GotFocus()
        With txtContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If Len(txtContrato.Text) < 5 Then txtContrato.Text = F_Zero(txtContrato.Text, 5)
           Set cmdDadosContrato.ActiveConnection = CnnConexao
               cmdDadosContrato.CommandText = "SPVendas_ReturnDadosContrato"
           Set rstDadosContrato = cmdDadosContrato.Execute(, txtContrato.Text, adCmdStoredProc)
           With rstDadosContrato
                If .RecordCount > 0 Then
                   If !Situacao = "ENCERRADO" Then
                       S_ErroBox "Contrato já encerrado.", _
                                 "Informe um contrato em vigência.", _
                                 "Consistência de Dados"
                       Exit Sub
                    End If
                Else
                
                End If
           End With
           SDadosContrato
           SEquipamentosContrato
           txtObservacao.SetFocus
        End If
End Sub

Private Sub txtContrato_LostFocus()
         txtContrato.BackColor = IniColorLostFocus
End Sub
 
Private Sub SEfetivarDevolucao()
            
On Error GoTo ErroSEfetivarDevolucao

            If vrtStatus.Text = "EFETIVADA" Then
                     S_ErroBox "Esta Devolução já foi Efetivada.", "Faça uma nova Devolução ", "Verificação de Dados..."
                     Exit Sub
            End If
            If LabelCodigo.Caption = "" Then
                     S_ErroBox "Salve a Devolução primeiro e depois clique em Efetivar para confirmar a Devolução.", "Salve a Devolução", "Verificação de Dados..."
                     Exit Sub
            End If
                               
           'efetivando a Devolução
            If MsgBox("Confirma a Efetivação da Devolução?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Gravação...") = vbNo Then GoTo GoSToNaoEfetiva

            With rstDevolucoesParciais
                 !FlagDevolucaoEfetivada = True
                  .Update
            End With
            Dim CountDetalhes As Integer
             
            For CountDetalhes = 1 To MSHFlexGrid.Rows - 1
                    If Trim(MSHFlexGrid.TextMatrix(CountDetalhes, 6)) <> vbNullString Then
                       If Trim(MSHFlexGrid.TextMatrix(CountDetalhes, 6)) > 0 Then
                                                                
                                CnnConexao.Execute "Update Vendas_OrcamentosEquipamento set FlagDevolvido = True " & _
                                                   ", QuantidadeDevolvida = QuantidadeDevolvida + " & MSHFlexGrid.TextMatrix(CountDetalhes, 6) & _
                                                   ", DataDevolucao = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 7) & "'" & _
                                                   "  Where ID_OrcamentoEquipamento = " & MSHFlexGrid.TextMatrix(CountDetalhes, 8)
                                                                
                              
                                'Se Devolveu tudo libera o Patrimonio
                                If MSHFlexGrid.TextMatrix(CountDetalhes, 5) = MSHFlexGrid.TextMatrix(CountDetalhes, 6) Then
'                                     CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = 0 , " & _
'                                                       " ID_Pedido = 0 , " & _
'                                                       " ID_Obra = 0 , " & _
'                                                       " Contrato = Null " & _
'                                                       " Where ID_Produto = " & MSHFlexGrid.TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 3) & "'"
                                
                                     Dim cmdAtualizaPatrimonioAnterior As New ADODB.Command
                                     Dim parAtualizaPatrimonioAnterior As New ADODB.Parameter
                                     'Libera o Patrimonio pela procedure
                                     With cmdAtualizaPatrimonioAnterior
                                           Set .ActiveConnection = CnnConexao
                                               .CommandText = "SPUpdate_PatrimonioSubstituido"
                                               .CommandType = adCmdStoredProc
                                           Set parAtualizaPatrimonioAnterior = .CreateParameter("parPatrimonioAtual", adChar, , 50, MSHFlexGrid.TextMatrix(CountDetalhes, 3)): .Parameters.Append parAtualizaPatrimonioAnterior
                                           Set parAtualizaPatrimonioAnterior = .CreateParameter("parIDCliente", adInteger, , , 0): .Parameters.Append parAtualizaPatrimonioAnterior
                                           Set parAtualizaPatrimonioAnterior = .CreateParameter("parIDObra", adInteger, , , 0): .Parameters.Append parAtualizaPatrimonioAnterior
                                           Set parAtualizaPatrimonioAnterior = .CreateParameter("parIDPedido", adInteger, , , 0): .Parameters.Append parAtualizaPatrimonioAnterior
                                           Set parAtualizaPatrimonioAnterior = .CreateParameter("parContrato", adChar, , 50, ""): .Parameters.Append parAtualizaPatrimonioAnterior
                                           .Execute
                                     End With
                                     Set cmdAtualizaPatrimonioAnterior = Nothing
                                     Set parAtualizaPatrimonioAnterior = Nothing
                                End If
                       End If
                    End If
            Next
              
    
    S_Message "Gravando os Acessorios "
            For CountDetalhes = 1 To MSHFlexGridAcessorios.Rows - 1
               If Trim(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5)) <> vbNullString Then
                   If Trim(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5)) > 0 Then
                                                           
                           CnnConexao.Execute "Update Vendas_OrcamentosAcessorios set FlagDevolvido = True " & _
                                              ", QuantidadeDevolvida = QuantidadeDevolvida + " & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5) & _
                                              ", DataDevolucao = '" & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 6) & "'" & _
                                              "  Where ID_OrcamentoAcessorio = " & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 7)
                   End If
               End If
            Next
             
            If FlagModuloMObile Then ExportarDevolucao
            
            MsgBox "Efetivação da Devolução concluida com Sucesso...", vbExclamation, "Efetivação com sucesso. "
            SToNew
             
GoSToNaoEfetiva:
             Exit Sub
             
ErroSEfetivarDevolucao:
     S_ErroBox "Erro na efetivação da Devolução...", "Verificar informações na grade de Equipamentos.", "Verificação de Tabelas..."

End Sub


Private Sub txtObservacao_GotFocus()
        With txtObservacao
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             With MSHFlexGrid
                   .Col = 1
                   .Row = 1
                   .SetFocus
              End With
         End If
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub
