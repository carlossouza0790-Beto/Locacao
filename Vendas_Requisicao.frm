VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "fm20.dll"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form VendasSubstituicaoEquipamentos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Substituição de Equipamentos"
   ClientHeight    =   7950
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   13755
   Icon            =   "Vendas_Requisicao.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7950
   ScaleWidth      =   13755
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
      TabIndex        =   51
      Top             =   1200
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame Frame2 
      Height          =   2895
      Left            =   9600
      TabIndex        =   39
      Top             =   960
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
         ForeColor       =   &H00000080&
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   40
         ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
         Top             =   1800
         Width           =   2055
      End
      Begin VB.Label LabelData 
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
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   120
         TabIndex        =   44
         ToolTipText     =   "Data atual do orçamento."
         Top             =   960
         Width           =   2070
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
         ForeColor       =   &H00000080&
         Height          =   375
         Left            =   120
         TabIndex        =   43
         ToolTipText     =   "Número do Orçamento."
         Top             =   480
         Width           =   2055
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Substituição Nº:"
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
         Index           =   1
         Left            =   120
         TabIndex        =   42
         Top             =   240
         Width           =   2055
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   13
         Left            =   600
         TabIndex        =   41
         Top             =   1440
         Width           =   1185
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2895
      Left            =   120
      TabIndex        =   17
      Top             =   960
      Width           =   8895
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
         ForeColor       =   &H000000FF&
         Height          =   300
         Left            =   6645
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   50
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   240
         Width           =   1455
      End
      Begin VB.TextBox txtObservacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   47
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   2400
         Width           =   6615
      End
      Begin VB.TextBox txtObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   46
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   2040
         Width           =   6615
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
         Left            =   9120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   38
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox txtCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   36
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   960
         Width           =   6615
      End
      Begin VB.TextBox txtBairro 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1485
         MaxLength       =   50
         TabIndex        =   30
         Tag             =   "C"
         Top             =   1680
         Width           =   2415
      End
      Begin VB.TextBox txtEndereço 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1485
         MaxLength       =   50
         TabIndex        =   29
         Tag             =   "C"
         Top             =   1320
         Width           =   6615
      End
      Begin VB.TextBox txtCidade 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   4740
         MaxLength       =   50
         TabIndex        =   28
         Tag             =   "C"
         Top             =   1680
         Width           =   2295
      End
      Begin VB.TextBox txtEstado 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   7485
         MaxLength       =   2
         TabIndex        =   27
         Tag             =   "C"
         Top             =   1680
         Width           =   615
      End
      Begin VB.TextBox txtInicioContrato 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   26
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox txtContrato 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         MaxLength       =   20
         TabIndex        =   21
         ToolTipText     =   "Numero do Contrato"
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtDiasContrato 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   4125
         MaxLength       =   20
         TabIndex        =   20
         ToolTipText     =   "Dias para"
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox txtVencimentoLocacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   6645
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   19
         ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
         Top             =   600
         Width           =   1455
      End
      Begin VB.TextBox txtSubContrato 
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   2685
         MaxLength       =   20
         TabIndex        =   18
         ToolTipText     =   "Versão do Contrato"
         Top             =   240
         Width           =   375
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Situação:"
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
         Left            =   5640
         TabIndex        =   49
         Top             =   240
         Width           =   840
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Obs.:"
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
         Index           =   5
         Left            =   840
         TabIndex        =   48
         Top             =   2400
         Width           =   465
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Obra:"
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
         Left            =   840
         TabIndex        =   45
         Top             =   2040
         Width           =   495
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
         Left            =   8760
         TabIndex        =   37
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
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
         Left            =   750
         TabIndex        =   35
         Top             =   960
         Width           =   660
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Endereço:"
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
         Index           =   0
         Left            =   480
         TabIndex        =   34
         Top             =   1320
         Width           =   930
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Bairro:"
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
         Left            =   825
         TabIndex        =   33
         Top             =   1680
         Width           =   585
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cidade:"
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
         Index           =   18
         Left            =   4020
         TabIndex        =   32
         Top             =   1680
         Width           =   705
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   7
         Left            =   7140
         TabIndex        =   31
         Top             =   1680
         Width           =   345
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contrato:"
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
         Index           =   11
         Left            =   600
         TabIndex        =   25
         Top             =   240
         Width           =   795
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Inicio:"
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
         Index           =   10
         Left            =   885
         TabIndex        =   24
         Top             =   600
         Width           =   510
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Dias:"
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
         Left            =   3525
         TabIndex        =   23
         Top             =   600
         Width           =   465
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Vcto. Locação:"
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
         Index           =   19
         Left            =   5205
         TabIndex        =   22
         Top             =   600
         Width           =   1335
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
      TabIndex        =   12
      Top             =   7320
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5295
      Left            =   12120
      ScaleHeight     =   5295
      ScaleWidth      =   1455
      TabIndex        =   0
      Top             =   960
      Width           =   1455
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   840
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
         Picture         =   "Vendas_Requisicao.frx":0E42
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   840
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
         Picture         =   "Vendas_Requisicao.frx":1A94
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
         Picture         =   "Vendas_Requisicao.frx":26E6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   4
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
         Picture         =   "Vendas_Requisicao.frx":43F0
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   5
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
         Picture         =   "Vendas_Requisicao.frx":5242
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Gravar ou Alterar um Pedido"
         Top             =   2760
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
         Picture         =   "Vendas_Requisicao.frx":555C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   7
         ToolTipText     =   "Limpar os campos para uma  nova  Ordem de Serviço."
         Top             =   3600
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
         Picture         =   "Vendas_Requisicao.frx":59AE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   8
         ToolTipText     =   "Sair do Pedido"
         Top             =   4440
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
         Picture         =   "Vendas_Requisicao.frx":6290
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
         Picture         =   "Vendas_Requisicao.frx":63EF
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
         Picture         =   "Vendas_Requisicao.frx":7041
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   10
         Left            =   0
         TabIndex        =   11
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
         Picture         =   "Vendas_Requisicao.frx":7C93
         BackColor       =   14215660
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid 
      Height          =   3015
      Left            =   120
      TabIndex        =   13
      ToolTipText     =   "Grade de Equipamentos.  Informe a quantidade devolvida."
      Top             =   4320
      Width           =   11820
      _ExtentX        =   20849
      _ExtentY        =   5318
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
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   13755
      _ExtentX        =   24262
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
      Picture         =   "Vendas_Requisicao.frx":856D
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   11640
      TabIndex        =   16
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   7560
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      Picture         =   "Vendas_Requisicao.frx":8589
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   14880
      Y1              =   7440
      Y2              =   7440
   End
   Begin VB.Label LabelOrcamento 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Substituição de Equipamentos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   435
      Index           =   0
      Left            =   0
      TabIndex        =   15
      Top             =   3840
      Width           =   11280
   End
End
Attribute VB_Name = "VendasSubstituicaoEquipamentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rstDevolucoesParciais As New ADODB.Recordset
Dim rstDevolucoesParciaisItens As New ADODB.Recordset
Dim sqlRequisicao As String
Dim sqlDevolucoesParciaisItens As String

Dim FlagEquipamentoValor As Boolean
Dim CountLine As Long
Dim VersaoWin As String

Dim aDiaFatura() As Integer
Dim LiUltimosRequisicaoID  As ListItem

Private Sub SDadosContrato()
        If txtContrato.Text = vbNullString Or txtSubContrato.Text = vbNullString Then
            S_ErroBox "Informe o numero do contrato e do sub contrato.", _
                      "Informe os campos obrigatorios.", _
                      "Consistência de Dados"
            Exit Sub
         End If
         
         Rem *** CARREGANDO DADOS DO CONTRATO ***
         Dim rstDadosContrato As New ADODB.Recordset
         Dim cmdDadosContrato As New ADODB.Command
         
         Set cmdDadosContrato.ActiveConnection = CnnConexao
             cmdDadosContrato.CommandText = "SPVendas_ReturnDadosContrato"
         Set rstDadosContrato = cmdDadosContrato.Execute(, txtContrato.Text & "/" & txtSubContrato.Text, adCmdStoredProc)
         With rstDadosContrato
                If .RecordCount > 0 Then
                   If !Situacao = "ENCERRADO" Then
                       S_ErroBox "Contrato já encerrado.", _
                                 "Informe um contrato em vigência.", _
                                 "Consistência de Dados"
                       Exit Sub
                    End If
                
                    txtIDOrçamento.Text = IIf(IsNull(!ID_Orcamento), vbNullString, !ID_Orcamento)
                    txtSituacao.Text = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                    txtInicioContrato.Text = IIf(IsNull(!DataInicioContrato), vbNullString, !DataInicioContrato)
                    txtDiasContrato.Text = IIf(IsNull(!DiasContrato), vbNullString, !DiasContrato)
                    txtVencimentoLocacao.Text = IIf(IsNull(!DataVencimentoLocacao), vbNullString, !DataVencimentoLocacao)
                    txtCliente.Text = IIf(IsNull(!Cliente), vbNullString, !Cliente)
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
                   Do While Not .EOF
                            If Not IsNull(!ID_Equipamento) Then
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Equipamento
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!Patrimonio), vbNullString, !Patrimonio)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!UnidadeMedida), vbNullString, !UnidadeMedida)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = 1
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


Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Dim CountForButton As Integer
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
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


Private Sub MSHFlexGrid_KeyUp(KeyCode As Integer, Shift As Integer)
          If KeyCode = vbKeyDelete Then
            If MsgBox("Deseja Excluir esta Forma de Pagamento ?", _
                         vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                         "Pedido de Exclusão de Preços") = vbYes Then
               MSHFlexGrid.RemoveItem MSHFlexGrid.Row
            End If
         End If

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

Private Sub SGradeTitulo()
        S_Message "Cria o cabecalho..."
                  With MSHFlexGrid
                       .Clear: .Rows = 2: .Cols = 7: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Código": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Descrição": .ColWidth(2) = 5500: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Patrimonio": .ColWidth(3) = 1250: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Unid.": .ColWidth(4) = 700: .ColAlignment(4) = flexAlignLeftCenter
                       .Col = 5: .Text = "Qtde Pedida": .ColWidth(5) = 1400: .ColAlignment(5) = flexAlignRightCenter
                       .Col = 6: .Text = "Qtde Devolvida": .ColWidth(6) = 1800: .ColAlignment(6) = flexAlignRightCenter
                       .Row = 1: .Col = 2
                   End With
                   S_EndOFMessage
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Vendas_Requisicao|ID_Requisicao/DataCadastro|ID_Requisicao/DataCadastro|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub SToReport()
          Dim WhatReport As String

          S_Message "Verificando existencia da estrutura do relatório"
                    WhatReport = IniPathStructureReport & "rptVendasRequisicao.rpt"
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

          S_Message "Procura o  Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(WhatReport)

          S_Message "Parametros redefinidos pelo sistema..."
                    S_ImpPreview

          S_Message "Carregando View do Relatório..."
                    pCrystalReport.RecordSelectionFormula = "{Vendas_Requisicao.ID_Requisicao}=" & vrtIDRequisicao.Text & _
                                                            " and {Vendas_Requisicao.FlagExclusao}=False"
                    pCrystalReport.FormulaFields.GetItemByName("ParameterMarketing").Text = "'" & IniReportParameterMarketing & "'"
                    pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & IniReportParameterObservation & "'"
                    pCrystalReport.FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", "'False'")
                    
          S_Message "Localizando base de dados para relatório..."
                    For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next

           ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
           ToolsIimpression.CRViewerRelatorios.ViewReport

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
        If IniToEnvironmentTratamentoDeErros Then
           'On Error GoTo 0
        Else
           'On Error GoTo errGoSToLoad
        End If

        With rstDevolucoesParciais
                LabelCodigo.Caption = F_Zero(CStr(rstDevolucoesParciais!ID_DevolucaoParcial), 5)
                txtContrato.Text = IIf(IsNull(!Contrato), Null, !Contrato)
                txtSubContrato.Text = IIf(IsNull(!SubContrato), Null, !SubContrato)
                LabelData.Caption = IIf(IsNull(!DataCadastro), Null, !DataCadastro)
        End With
        SDadosContrato
        
        
        Rem *** CARREGANDO ITENS DA DEVOLUÇÃO PARCIAL ***
        Dim rstEquipamentos As New ADODB.Recordset
        Dim cmdEquipamentos As New ADODB.Command
         
        Set cmdEquipamentos.ActiveConnection = CnnConexao
            cmdEquipamentos.CommandText = "SPVendas_ReturnDevolucaoEquipamentosItens"
        Set rstEquipamentos = cmdEquipamentos.Execute(, Array(argID, EmpresaID), adCmdStoredProc)
        With rstEquipamentos
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                   
                Do While Not .EOF
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Equipamento
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!Patrimonio), vbNullString, !Patrimonio)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!Quantidade), 0, !Quantidade)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = IIf(IsNull(!QuantidadeDevolvida), 0, !QuantidadeDevolvida)
                         MSHFlexGrid.AddItem vbNullString
                         .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
        End With
        S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGrid
        Rem *******************************************

      
        MSHFlexGrid.Row = 1
        MSHFlexGrid.Col = 5
        MSHFlexGrid.SetFocus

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

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           'On Error GoTo 0
        Else
           'On Error GoTo errGoSToSave
        End If

        Dim IDRequisicao As Long
        Dim CountDetalhes As Integer
        Dim xContaDetalhe As Integer
        
        If MsgBox("Verifique se as informações estão corretas pois a Requisição não pode ser alterada.", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Gravação...") = vbNo Then GoTo GoSToSave

        S_Message "Gravando"
                  With rstDevolucoesParciais
                       If Trim(vrtIDRequisicao.Text) = vbNullString Then
                          .AddNew
                          !ID_Empresa = EmpresaID
                          !Contrato = IIf(IsNull(txtContrato.Text), vbNullString, txtContrato.Text)
                          !SubContrato = IIf(IsNull(txtSubContrato.Text), vbNullString, txtSubContrato.Text)
                          !Elaborado = pUsuarioLogado
                          !Observacao = IIf(IsNull(txtObservacao.Text), vbNullString, txtObservacao.Text)
                          If IsNull(!DataCadastro) Then !DataCadastro = Date
                          .Update
                          Let IDRequisicao = !ID_DevolucaoParcial
                       End If
                   End With

                   Rem *** ITEM DA REQUISIÇÃO **************************
                   S_Message "Gravando os detalhes da Requisicao"
                            Dim cmdInsetItens As New ADODB.Command
                            Dim parInsetItens As New ADODB.Parameter
                             
                            With cmdInsetItens
                                 Set .ActiveConnection = CnnConexao
                                 For CountDetalhes = 1 To MSHFlexGrid.Rows - 1
                                    If Trim(MSHFlexGrid.TextMatrix(CountDetalhes, 6)) <> vbNullString Then
                                        CnnConexao.Execute "Insert Into Vendas_DevolucoeParciaisItens (ID_Empresa, ID_Orcamento, ID_Equipamento, Codigo, Descricao, Patrimonio, Unidade, Quantidade, QuantidadeDevolvida,  DataCadastro) " & _
                                                     "Values " & _
                                                     "(" & EmpresaID & ", " & IDRequisicao & ", " & MSHFlexGrid.TextMatrix(CountDetalhes, 0) & ", '" & MSHFlexGrid.TextMatrix(CountDetalhes, 1) & "', '" & MSHFlexGrid.TextMatrix(CountDetalhes, 2) & "','" & MSHFlexGrid.TextMatrix(CountDetalhes, 3) & "', '" & _
                                                         MSHFlexGrid.TextMatrix(CountDetalhes, 4) & "'," & MSHFlexGrid.TextMatrix(CountDetalhes, 5) & "," & MSHFlexGrid.TextMatrix(CountDetalhes, 6) & ",'" & Date & "')"
                                                                        
                                      
                                    End If
                                 Next
                                 Set cmdInsetItens = Nothing
                                 Set parInsetItens = Nothing
                            End With
                             
                         SToNew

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
            If TypeOf Controles Is Combo Then Controles.ID = 0
        Next

        SGradeTitulo

        txtContrato.SetFocus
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

Private Sub MSHFlexGrid_KeyPress(KeyAscii As Integer)
          If IniToEnvironmentTratamentoDeErros Then
             'On Error GoTo 0
          Else
             'On Error GoTo errMshfDetalhesKeyPress
          End If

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
                                            If .Rows > .Row Then .Row = .Row + 1
                                         End If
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

Private Sub txtAutomatico_Change()
        S_Message "Busca pelo orçamento..."
                   If Trim(txtAutomatico.Text) <> vbNullString Then
                      With rstDevolucoesParciais
                           If .RecordCount > 0 Then .MoveFirst
                              .Find "ID_Requisicao=" & txtAutomatico.Text
                              If Not .EOF Then SToLoad !ID_Requisicao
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
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoForm_Load
        End If

        S_Message "Acionando Janela de Requisicao..."
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  Me.Left = (HBSLoc.Width - Me.Width) / 2
                  Me.Top = 60
                  HBSLoc.Menu_Empresas.Enabled = False
                  S_Windows Me, "Devolução Parcial de Equipamentos", "Devolução.", True, True
                  vrtIDRequisicao.BackColor = RGB(192, 223, 239)
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_DevolucoesParciais") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Vendas_DevolucoeParciaisItens") Then GoTo GoF_ResearchTables
                 

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let sqlRequisicao = "Select * From Vendas_DevolucoesParciais " & _
                                     "Where (((Vendas_DevolucoesParciais.FlagExclusao)=False) and ((Vendas_DevolucoesParciais.ID_Empresa)=" & EmpresaID & "))"

                  Let sqlDevolucoesParciaisItens = "Select * From Vendas_DevolucoeParciaisItens " & _
                                                   "Where (((Vendas_DevolucoeParciaisItens.FlagExclusao)=False) and ((Vendas_DevolucoeParciaisItens.ID_Empresa)=" & EmpresaID & "))"

        S_Message "Abrindo o arquivo de Orçamentos..."
                  Set rstDevolucoesParciais = CreateObject("ADODB.RecordSet")
                  Set rstDevolucoesParciais.ActiveConnection = CnnConexao
                  rstDevolucoesParciais.Open sqlRequisicao, , adOpenKeyset, adCmdTable

        S_Message "Abrindo o arquivo de Orçamentos Equipamentos..."
                  Set rstDevolucoesParciaisItens = CreateObject("ADODB.RecordSet")
                  Set rstDevolucoesParciaisItens.ActiveConnection = CnnConexao
                  rstDevolucoesParciaisItens.Open sqlDevolucoesParciaisItens, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  S_ShotCutKeyBaseboard rstDevolucoesParciais.AbsolutePosition, rstDevolucoesParciais.RecordCount, Me
                  SGradeTitulo
                  vrtElaborado = pUsuarioLogado
                  txtContrato.SetFocus
                  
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
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)

        rstDevolucoesParciais.Close
        Set rstDevolucoesParciais = Nothing
        rstDevolucoesParciaisItens.Close
        Set rstDevolucoesParciaisItens = Nothing

        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub txtContrato_GotFocus()
        With txtContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtSubContrato.SetFocus
End Sub

Private Sub txtContrato_LostFocus()
         txtContrato.BackColor = IniColorLostFocus
End Sub

Private Sub txtSubContrato_GotFocus()
         With txtSubContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtSubContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           
           SDadosContrato
           SEquipamentosContrato
        End If
End Sub

Private Sub txtSubContrato_LostFocus()
         txtSubContrato.BackColor = IniColorLostFocus
End Sub
