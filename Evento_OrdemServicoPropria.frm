VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form EventosOrdemServicoPropria 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Ordem de Serviço Propria"
   ClientHeight    =   7560
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   15075
   Icon            =   "Evento_OrdemServicoPropria.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7560
   ScaleWidth      =   15075
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameLançarEquipamentos 
      Caption         =   "Equipamentos"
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
      Height          =   3855
      Left            =   360
      TabIndex        =   21
      Top             =   2280
      Visible         =   0   'False
      Width           =   13935
      Begin VB.TextBox txtDescricao 
         Height          =   315
         Left            =   2280
         TabIndex        =   26
         Top             =   720
         Width           =   6735
      End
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
         Index           =   1
         Left            =   1800
         TabIndex        =   25
         Tag             =   "Pesquisar Equipamentos"
         Top             =   720
         Width           =   375
      End
      Begin VB.TextBox txtEquipamento 
         Height          =   315
         Left            =   240
         MaxLength       =   12
         TabIndex        =   24
         Top             =   720
         Width           =   1575
      End
      Begin VB.TextBox txtQuantidade 
         Height          =   315
         Left            =   10800
         MaxLength       =   12
         TabIndex        =   23
         Top             =   720
         Width           =   615
      End
      Begin VB.TextBox txtObservacaoEquipamento 
         Height          =   315
         Left            =   240
         MaxLength       =   80
         TabIndex        =   22
         Top             =   1440
         Width           =   11175
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   13
         Left            =   12120
         TabIndex        =   32
         ToolTipText     =   "Sair do lançamento de Equipamentos"
         Top             =   480
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "Evento_OrdemServicoPropria.frx":1CFA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   10
         Left            =   12120
         TabIndex        =   33
         ToolTipText     =   "Gravar Equipamento da O.S."
         Top             =   1440
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1296
         Caption         =   "Atualizar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Evento_OrdemServicoPropria.frx":1EEC
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   11
         Left            =   12120
         TabIndex        =   34
         ToolTipText     =   "Excluir Equipamento da O.S."
         Top             =   2400
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1296
         Caption         =   "  Excluir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Evento_OrdemServicoPropria.frx":20CB
         BackColor       =   14215660
      End
      Begin SimpleCombo.Combo ComboPatrimonios 
         Height          =   315
         Left            =   9120
         TabIndex        =   36
         Top             =   720
         Width           =   1575
         _ExtentX        =   2778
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
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   35
         Left            =   2280
         TabIndex        =   31
         Top             =   480
         Width           =   960
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo "
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   34
         Left            =   240
         TabIndex        =   30
         Top             =   480
         Width           =   735
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Patrimonio"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   0
         Left            =   9120
         TabIndex        =   29
         Top             =   480
         Width           =   1020
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   1
         Left            =   10800
         TabIndex        =   28
         Top             =   480
         Width           =   555
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   2
         Left            =   240
         TabIndex        =   27
         Top             =   1200
         Width           =   1170
      End
   End
   Begin VB.TextBox txtLinhaGrid 
      Height          =   315
      Left            =   600
      MaxLength       =   12
      TabIndex        =   19
      Top             =   3000
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.TextBox txtIDEquipamento 
      Height          =   315
      Left            =   120
      MaxLength       =   12
      TabIndex        =   18
      Top             =   3000
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6255
      Left            =   13200
      ScaleHeight     =   6255
      ScaleWidth      =   1935
      TabIndex        =   16
      Top             =   0
      Width           =   1935
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   6
         Left            =   0
         TabIndex        =   38
         ToolTipText     =   "Sair da Substituição de Equipamentos"
         Top             =   4680
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1296
         Caption         =   "Sair               "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Evento_OrdemServicoPropria.frx":22B2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   4
         Left            =   0
         TabIndex        =   39
         ToolTipText     =   "Relatórios"
         Top             =   1320
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1296
         Caption         =   "Ordem Serviço"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Evento_OrdemServicoPropria.frx":24A6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   5
         Left            =   0
         TabIndex        =   40
         ToolTipText     =   "Pesquisa Pedidos"
         Top             =   2160
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1296
         Caption         =   "Pesquisa          "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Evento_OrdemServicoPropria.frx":26A6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   7
         Left            =   0
         TabIndex        =   41
         ToolTipText     =   "Gravar ou Alterar um Fornecedor."
         Top             =   3000
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1296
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
         Picture         =   "Evento_OrdemServicoPropria.frx":28B1
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   8
         Left            =   0
         TabIndex        =   42
         ToolTipText     =   "Incluir um novo Cliente."
         Top             =   3840
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1296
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
         Picture         =   "Evento_OrdemServicoPropria.frx":2A3C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   1080
         TabIndex        =   43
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
         Picture         =   "Evento_OrdemServicoPropria.frx":2BD6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   1080
         TabIndex        =   44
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
         Picture         =   "Evento_OrdemServicoPropria.frx":2DAE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   45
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
         Picture         =   "Evento_OrdemServicoPropria.frx":2FB7
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   46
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
         Picture         =   "Evento_OrdemServicoPropria.frx":31C3
         BackColor       =   14215660
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2535
      Left            =   480
      TabIndex        =   6
      Top             =   0
      Width           =   9975
      Begin VB.TextBox vrtAutomatico 
         Height          =   315
         Left            =   600
         MaxLength       =   12
         TabIndex        =   37
         Top             =   240
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.TextBox txtIDOrcamento 
         Height          =   315
         Left            =   0
         MaxLength       =   12
         TabIndex        =   20
         Top             =   240
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.TextBox txtSubContrato 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   2880
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   17
         ToolTipText     =   "Referente ao Contrato"
         Top             =   600
         Width           =   375
      End
      Begin VB.TextBox txtContrato 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         MaxLength       =   6
         TabIndex        =   10
         ToolTipText     =   "Referente ao Contrato"
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox txtCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         TabIndex        =   9
         ToolTipText     =   "Cliente "
         Top             =   960
         Width           =   7215
      End
      Begin VB.TextBox txtObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         TabIndex        =   8
         ToolTipText     =   "Obra "
         Top             =   1320
         Width           =   7215
      End
      Begin VB.TextBox txtObservacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1485
         MaxLength       =   150
         TabIndex        =   7
         ToolTipText     =   "Observação"
         Top             =   1680
         Width           =   7215
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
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
         Index           =   10
         Left            =   405
         TabIndex        =   14
         Top             =   600
         Width           =   960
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
         Left            =   600
         TabIndex        =   13
         Top             =   960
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
         Left            =   810
         TabIndex        =   12
         Top             =   1320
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   5
         Left            =   825
         TabIndex        =   11
         Top             =   1680
         Width           =   540
      End
   End
   Begin VB.Frame Frame2 
      Height          =   2535
      Left            =   10560
      TabIndex        =   0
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
         ForeColor       =   &H00000080&
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   1
         ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
         Top             =   1800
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   13
         Left            =   600
         TabIndex        =   5
         Top             =   1440
         Width           =   1185
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "O. S. Própria Nº:"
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
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label LabelOrdemServico 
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
         TabIndex        =   3
         ToolTipText     =   "Número do Orçamento."
         Top             =   480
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
         ForeColor       =   &H00404040&
         Height          =   195
         Left            =   120
         TabIndex        =   2
         ToolTipText     =   "Data atual do orçamento."
         Top             =   960
         Width           =   2070
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid 
      Height          =   3375
      Left            =   120
      TabIndex        =   15
      ToolTipText     =   "Informe os Equipamentos para manutenção"
      Top             =   3000
      Width           =   12900
      _ExtentX        =   22754
      _ExtentY        =   5953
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
      Index           =   12
      Left            =   120
      TabIndex        =   35
      ToolTipText     =   "Incluir Equipamentos"
      Top             =   6480
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   1720
      Caption         =   "Incluir Equipamentos"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Evento_OrdemServicoPropria.frx":339D
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   12960
      TabIndex        =   47
      Top             =   6840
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
      Picture         =   "Evento_OrdemServicoPropria.frx":3582
      BackColor       =   16761024
      ForeColor       =   16764879
   End
End
Attribute VB_Name = "EventosOrdemServicoPropria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstOrdemServicoPropria As New ADODB.Recordset
Dim rstOrdemServicoPropriaItens As New ADODB.Recordset
Dim cmdOrdemServicoPropria As New ADODB.Command
Dim rstCarregaPatrimonio As New ADODB.Recordset
Dim cmdCarregaPatrimonio As New ADODB.Command
Dim sqlOrdemServicoPropria As String
Dim CountFor As Integer
Dim TotalEquipamentos As Integer
Dim IdOS As Long
Dim axControlarEstoque As Boolean

Private Sub SToLastRegister()
         If F_NavigateRegister(rstOrdemServicoPropria, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
         If F_NavigateRegister(rstOrdemServicoPropria, MOVE_NEXT, Me) Then SToLoad
End Sub
               
Private Sub SToPreviousRegister()
         If F_NavigateRegister(rstOrdemServicoPropria, MOVE_PREVIOUS, Me) Then SToLoad
End Sub
               
Private Sub SToFirstRegister()
         If F_NavigateRegister(rstOrdemServicoPropria, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SCarregaDadosContrato()
         Dim rstDadosContrato As New ADODB.Recordset
         Dim cmdDadosContrato As New ADODB.Command
         
         txtContrato.Text = F_Zero(txtContrato.Text, 5)
         Set cmdDadosContrato.ActiveConnection = CnnConexao
             cmdDadosContrato.CommandText = "SPVendas_ReturnDadosContrato"
         Set rstDadosContrato = cmdDadosContrato.Execute(, txtContrato.Text, adCmdStoredProc)
         With rstDadosContrato
                STituloGrade
                If .RecordCount > 0 Then
                    txtIDOrcamento.Text = IIf(IsNull(!ID_Orcamento), vbNullString, !ID_Orcamento)
                    txtSubContrato.Text = IIf(IsNull(!subcontrato), vbNullString, !subcontrato)
                    txtCliente.Text = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                    txtObra.Text = IIf(IsNull(!Obra), vbNullString, !Obra)
                Else
                     S_ErroBox "Contrato não encontrado.", _
                               "Informe numero de contrato existente.", _
                               "Consistência de Dados"
                      Exit Sub
                End If
         End With
         SEquipamentosContrato
         txtObservacao.SetFocus

End Sub
Private Sub SEquipamentosContrato()
         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command

         Set cmdEquipamentos.ActiveConnection = CnnConexao
             cmdEquipamentos.CommandText = "SPVendas_ReturnEquipamentosContrato"
         Set rstEquipamentos = cmdEquipamentos.Execute(, txtContrato.Text & "/" & txtSubContrato.Text, adCmdStoredProc)
         With rstEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            If Not IsNull(!ID_Equipamento) Then
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Equipamento
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!Patrimonio), vbNullString, !Patrimonio)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!quantidade), vbNullString, !quantidade - !QuantidadeDevolvida)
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

'         Rem *** CARREGANDO ACESSÓRIOS DO CONTRATO ***
'         Dim rstAcessorios As New ADODB.Recordset
'         Dim CmdAcessorios As New ADODB.Command
'
'         Set CmdAcessorios.ActiveConnection = CnnConexao
'             CmdAcessorios.CommandText = "SPVendas_ReturnAcessoriosContrato"
'         Set rstAcessorios = CmdAcessorios.Execute(, txtContrato.Text & "/" & txtSubContrato.Text, adCmdStoredProc)
'         With rstAcessorios
'                If .RecordCount > 0 Then
'                   .MoveLast: .MoveFirst
'                   If !Situacao = "ENCERRADO" Then
'                       S_ErroBox "Contrato já encerrado.", _
'                                "Informe numero de contrato aberto.", _
'                                "Consistência de Dados"
'                       Exit Sub
'                   End If
'                   Do While Not .EOF
'                            If Not IsNull(!ID_Acessorio) Then
'                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Acessorio
'                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
'                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
'                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
'                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!Quantidade), vbNullString, !Quantidade)
'                                    MSHFlexGrid.AddItem vbNullString
'
'                            End If
'                            .MoveNext
'                   Loop
'                End If
'                .Close
'                Set rstEquipamentos = Nothing
'                Set cmdEquipamentos = Nothing
'         End With
'         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGrid
End Sub
Private Function FEquipamentoLocado() As Boolean
        Dim rstVerificaEquipamento As New ADODB.Recordset
        Dim cmdVerificaEquipamento As New ADODB.Command

       Set cmdVerificaEquipamento.ActiveConnection = CnnConexao
           cmdVerificaEquipamento.CommandText = "SP_ReturnVerificaEquipamentoEstaLocado"
       Set rstVerificaEquipamento = cmdVerificaEquipamento.Execute(, ComboPatrimonios.Text, adCmdStoredProc)
       With rstVerificaEquipamento
            If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                    If !Situacao = "LOCADO" And Not !FlagControlarEstoque Then
                       MsgBox "Este Patrimônio encontra-se locado. Orçamento " & !ID_Orcamento, vbExclamation, "Consistência de Dados"
                       ComboPatrimonios.id = 0
                       FEquipamentoLocado = True
                       Exit Function
                    End If
                    .MoveNext
                Loop
            Else
                  S_ErroBox "Patrimonio não foi localizado", _
                            "Verifique se houve o cadastro deste Patrimonio para este equipamento.", _
                            "Validação de Campo..."
                 ComboPatrimonios.id = 0
                  ComboPatrimonios.SetFocus
                  Exit Function
            End If
      End With
      FEquipamentoLocado = False

End Function
Private Sub SToLoad()
         
        On Error GoTo errGoSToLoad

        SToNew
                    
        With rstOrdemServicoPropria
        
                S_Message "Carregando do informação do banco de dados..."
                LabelOrdemServico.Caption = F_Zero(!ID_OrdemServico, 5)
                
                Dim rstCarregarDados As New ADODB.Recordset
                Dim rstCarregarDadosItens As New ADODB.Recordset
                Dim cmdCarregarDados As New ADODB.Command
                Dim cmdCarregarDadosItens As New ADODB.Command
         
                Set cmdCarregarDados.ActiveConnection = CnnConexao
                    cmdCarregarDados.CommandText = "SP_ReturnOrdemServicoPropria"
                Set rstCarregarDados = cmdCarregarDados.Execute(, LabelOrdemServico.Caption, adCmdStoredProc)
                With rstCarregarDados
                     If .RecordCount > 0 Then
                         .MoveLast: .MoveFirst
                         If Not IsNull(!Contrato) Then txtContrato.Text = !Contrato
                         If Not IsNull(!Cliente) Then txtCliente.Text = !Cliente
                         If Not IsNull(!Obra) Then txtObra.Text = !Obra
                         If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                         If Not IsNull(!DataCadastro) Then LabelData.Caption = !DataCadastro
                         If Not IsNull(!Elaborado) Then vrtElaborado = !Elaborado
                      End If
                End With
                
                
               Set cmdCarregarDadosItens.ActiveConnection = CnnConexao
                    cmdCarregarDadosItens.CommandText = "SP_ReturnOrdemServicoPropriaItens"
                Set rstCarregarDadosItens = cmdCarregarDadosItens.Execute(, LabelOrdemServico.Caption, adCmdStoredProc)
                With rstCarregarDadosItens
                    STituloGrade
                    If .RecordCount > 0 Then
                            .MoveLast: .MoveFirst
                            Do While Not .EOF
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_OrdemServico
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!Patrimonio), vbNullString, !Patrimonio)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!Observacao), vbNullString, !Observacao)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = IIf(!FlagLiberado, "LIBERADO", "EM MANUTENÇÃO")
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 7) = IIf(IsNull(!ID_OrdemServicoItem), vbNullString, !ID_OrdemServicoItem)
                                    
                                    MSHFlexGrid.AddItem vbNullString
                                    .MoveNext
                            Loop
                    End If
                 End With
        End With

        
errGoSToLoad:
        S_EndOFMessage
End Sub
Private Sub SLiberarEquipamentos()
        If MsgBox("Confirma Liberação dos Equipamentos Marcados?", _
                   vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                   "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                          

        With MSHFlexGrid
               For CountFor = 1 To .Rows - 1
                  
                   If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                          .Col = 1
                          .Row = CountFor
                          If .CellBackColor = vbGreen Then
                                  
                                 CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio Set " & _
                                                    "  FlagManutencao = False " & _
                                                    " Where Patrimonio = '" & .TextMatrix(CountFor, 4) & "'"
                                  
                                 CnnConexao.Execute "Update Eventos_OrdemServicoPropriaItens Set " & _
                                                    "  FlagLiberado = true " & _
                                                    " Where ID_OrdemServicoItem = " & .TextMatrix(CountFor, 9)
                          End If
                   End If
               Next
         End With
         MsgBox "Operação concluida com sucesso...", vbExclamation, "Equipamentos Liberados"
         
         
GoSToSave:
         S_EndOFMessage
End Sub
Private Sub SToExit()
        Unload Me
End Sub
Private Sub SDadosProdutos()
         Dim rstProduto As New ADODB.Recordset
         Dim cmdProduto As New ADODB.Command
         
         Set cmdProduto.ActiveConnection = CnnConexao
            'cmdProduto.CommandText = IIf(CboPesquisar.ID = 1, "SP_ReturnDadosProduto", "SP_ReturnDadosAcessorios")
            cmdProduto.CommandText = "SP_ReturnDadosProduto"
         Set rstProduto = cmdProduto.Execute(, txtEquipamento.Text, adCmdStoredProc)
         With rstProduto
                If .RecordCount > 0 Then
                    txtDescricao.Text = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                    txtQuantidade.Text = 1
                    ComboPatrimonios.SetFocus
                Else
                    S_ErroBox "Equipamento não foi encontrado.", _
                              "Informe um codigo de Equipamento valido.", _
                              "Validação de dados."
                    txtEquipamento.Text = vbNullString
                    txtEquipamento.SetFocus
                End If
         End With
End Sub

Private Sub SDadosEquipamento()
        On Error GoTo errorSdados
      
        If txtEquipamento.Text = vbNullString Then Exit Sub
        
        Dim rstEquipamento As New ADODB.Recordset
        Dim cmdEquipamento As New ADODB.Command
       
        Set cmdEquipamento.ActiveConnection = CnnConexao
            cmdEquipamento.CommandText = "SPVendas_ReturnEquipamentoOrcamento"
        Set rstEquipamento = cmdEquipamento.Execute(, Array(txtEquipamento.Text, EmpresaID), adCmdStoredProc)
        With rstEquipamento
             
             If .RecordCount > 0 Then
                If LabelOrdemServico.Caption <> vbNullString And txtIDEquipamento.Text <> vbNullString And txtIDEquipamento.Text <> !ID_Produto Then
                    S_ErroBox "Equipamento não pode ser alterado", _
                              "Exclua o equipamento se houve o cadastro deste equipamento.", _
                              "Validação de Campo..."
                     txtEquipamento.Text = vbNullString
                     txtEquipamento.SetFocus
                     Exit Sub
                End If
                txtIDEquipamento.Text = !ID_Produto
                txtDescricao.Text = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                txtQuantidade.Text = 1
                axControlarEstoque = IIf(IsNull(rstEquipamento!FlagControlarEstoque), False, rstEquipamento!FlagControlarEstoque)
            Else
               S_ErroBox "Equipamento não foi localizado", _
                         "Verifique se houve o cadastro deste equipamento.", _
                         "Validação de Campo..."
               txtEquipamento.Text = vbNullString
               txtEquipamento.SetFocus
               Exit Sub
            End If
       End With
       rstEquipamento.Close
       Set rstEquipamento = Nothing
       Set cmdEquipamento = Nothing
    
    
       Set cmdCarregaPatrimonio.ActiveConnection = CnnConexao
           cmdCarregaPatrimonio.CommandText = IIf(axControlarEstoque, "SPVendas_ReturnPatrimonioEquipamentoControlaEstoque", "SPVendas_ReturnPatrimonioEquipamento")
       Set rstCarregaPatrimonio = cmdCarregaPatrimonio.Execute(, txtIDEquipamento.Text, adCmdStoredProc)
       If rstCarregaPatrimonio.RecordCount = 0 And Not axControlarEstoque Then
            S_ErroBox "Este equipamento não tem patrimonio disponivel", _
                      "Verifique o cadastro do Equipamento", _
                      "Validação de Campo..."
            txtEquipamento.Text = vbNullString
            txtEquipamento.SetFocus
            Exit Sub
       Else
            rstCarregaPatrimonio.MoveLast: rstCarregaPatrimonio.MoveFirst
            ComboPatrimonios.DataArray = rstCarregaPatrimonio.GetRows(rstCarregaPatrimonio.RecordCount)
            rstCarregaPatrimonio.MoveFirst
       End If
                
       If axControlarEstoque Then
            If Not IsNull(rstCarregaPatrimonio!Patrimonio) Then ComboPatrimonios.id = rstCarregaPatrimonio!ID_Patrimonio
       Else
            If rstCarregaPatrimonio.RecordCount = 1 Then
                 If Not IsNull(rstCarregaPatrimonio!Patrimonio) Then ComboPatrimonios.id = rstCarregaPatrimonio!ID_Patrimonio
            Else
                 ComboPatrimonios.id = 0
            End If
       End If
       ComboPatrimonios.SetFocus
       rstCarregaPatrimonio.Close
       Set rstCarregaPatrimonio = Nothing
       Set cmdCarregaPatrimonio = Nothing
       
errorSdados:
      S_EndOFMessage
        
End Sub
Private Sub StoIncluirPatrimonio()
        If Not FOSPropria("Equipamento") Then GoTo GoStoIncluirPatrimonio
        If Not FOSPropria("Patrimonio") Then GoTo GoStoIncluirPatrimonio
        If Not FOSPropria("Quantidade") Then GoTo GoStoIncluirPatrimonio
        
        With MSHFlexGrid
                    .TextMatrix(IIf(txtLinhaGrid.Text <> vbNullString, txtLinhaGrid.Text, .Rows - 1), 0) = IIf(IsNull(txtIDEquipamento.Text), vbNullString, txtIDEquipamento.Text)
                    .TextMatrix(IIf(txtLinhaGrid.Text <> vbNullString, txtLinhaGrid.Text, .Rows - 1), 1) = IIf(IsNull(txtEquipamento.Text), vbNullString, txtEquipamento.Text)
                    .TextMatrix(IIf(txtLinhaGrid.Text <> vbNullString, txtLinhaGrid.Text, .Rows - 1), 2) = IIf(IsNull(txtDescricao.Text), vbNullString, txtDescricao.Text)
                    .TextMatrix(IIf(txtLinhaGrid.Text <> vbNullString, txtLinhaGrid.Text, .Rows - 1), 3) = IIf(IsNull(ComboPatrimonios.Text), vbNullString, ComboPatrimonios.Text)
                    .TextMatrix(IIf(txtLinhaGrid.Text <> vbNullString, txtLinhaGrid.Text, .Rows - 1), 4) = IIf(IsNull(txtQuantidade.Text), 0, txtQuantidade.Text)
                     .TextMatrix(IIf(txtLinhaGrid.Text <> vbNullString, txtLinhaGrid.Text, .Rows - 1), 5) = IIf(IsNull(txtObservacaoEquipamento.Text), vbNullString, txtObservacaoEquipamento.Text)
        End With
        FrameLançarEquipamentos.Visible = False
        
GoStoIncluirPatrimonio:
         S_EndOFMessage
End Sub
Private Function FOSPropria(argString As String) As Boolean

          Dim Flag As Boolean

          Let Flag = True

          Select Case argString
                Case "Equipamento"
                    If Trim(txtEquipamento.Text) = vbNullString Then
                       S_ErroBox "O Equipamento não foi informado.", _
                                 "Informe o equipamento.", _
                                 "Validação de Campo..."
                       Flag = False
                    End If
                 
                 Case "Patrimonio"
                      If ComboPatrimonios.Text = vbNullString Then
                         S_ErroBox "O Patrimonio não foi informado.", _
                                   "É necessário informar um Patrimonio para a manutenção.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                
                 Case "Quantidade"
                      If txtQuantidade.Text = vbNullString Then
                        S_ErroBox "A quantidade não foi informada...", _
                                  "É necessário informar a quantidade Obra para para a manutenção.", _
                                  "Validação de Campos"
                        Let Flag = False
                      End If
                      
          End Select

          If Not Flag Then
             Select Case argString
                    Case "Equipamento": txtEquipamento.SetFocus
                    Case "Patrimonio": ComboPatrimonios.SetFocus
                    Case "Quantidade": txtQuantidade.SetFocus
            End Select
          End If

          FOSPropria = Flag
          S_EndOFMessage

End Function

Private Sub cmdSearch_Click(Index As Integer)
        With ToolsSensitiveSearchCadastros
            .PassVarWhoForm = Me.Name
            Select Case Index
                     Case 1: .PassVarWhoField = "Produtos"
              End Select
            .Show
        End With
End Sub

Private Sub ComboPatrimonios_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If ComboPatrimonios.id > 0 Then txtQuantidade.SetFocus
        End If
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

        Let sqlOrdemServicoPropria = "Select * From Eventos_OrdemServico " & _
                                     "Where FlagOSPropria = true and FlagExclusao=False  " & _
                                     "order by ID_OrdemServico"

        S_Message "Abrindo o arquivo de Pedidos..."
                  Set rstOrdemServicoPropria = CreateObject("ADODB.RecordSet")
                  Set rstOrdemServicoPropria.ActiveConnection = CnnConexao
                  rstOrdemServicoPropria.Open sqlOrdemServicoPropria, , adOpenKeyset, adCmdTable
       'SCombos
        STituloGrade
        SToNew
                
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            SToExit
            Exit Sub
        
errGoForm_Load:
          Resume Next
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstOrdemServicoPropria.Close
End Sub


Private Sub STituloGrade()
            With MSHFlexGrid
                       .Clear: .Rows = 2: .Cols = 8: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Codigo": .ColWidth(1) = 1300: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Equipamento": .ColWidth(2) = 4440: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Patrimonio": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Qtde.": .ColWidth(4) = 600: .ColAlignment(4) = flexAlignRightCenter
                       .Col = 5: .Text = "Observação": .ColWidth(5) = 3020: .ColAlignment(5) = flexAlignLeftCenter
                       .Col = 6: .Text = "Status": .ColWidth(6) = 2000: .ColAlignment(6) = flexAlignCenterCenter
                       .Col = 7: .ColWidth(7) = 0
                       .Row = 1: .Col = 2
            End With
            
            
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
          Select Case Index
                   Case 13: FrameLançarEquipamentos.Visible = False
                   Case 12
                           With FrameLançarEquipamentos
                                .Visible = True
                                .Top = 2520
                                .BackColor = RGB(168, 168, 168) '    RGB(72, 61, 139)
                           End With
                           mcroundbuttonMenu(10).BackColor = RGB(168, 168, 168)
                           mcroundbuttonMenu(11).BackColor = RGB(168, 168, 168)
                           mcroundbuttonMenu(13).BackColor = RGB(168, 168, 168)
                           
                           StoNewEquipamentos
                           txtEquipamento.SetFocus
                   Case 11: StoExcludePatrimonio
                   Case 10: StoIncluirPatrimonio
                   Case 9: SToExit
                   Case 8: SToNew
                   Case 7: SToSave
                   Case 6: SToExit
                   Case 5: SToSearch
                   Case 4: SToReport
                   Case 3: SToLastRegister
                   Case 2: SToNextRegister
                   Case 1: SToPreviousRegister
                   Case 0: SToFirstRegister
         End Select
End Sub
Private Sub StoExcludePatrimonio()
 On Error GoTo SErrorSExcluirEquipamento
        If LabelOrdemServico.Caption <> vbNullString Then
                S_ErroBox "Ordem de Serviço já lançada. Não pode excluir o equipamento", _
                          "Libere o equipamento em Eventos - Liberação de Equipamentos.", _
                          "Validação de Campo..."
                Exit Sub
        End If
    
        Dim xExcluir As String
        If MsgBox(xExcluir & vbCrLf & "Deseja Realmente excluir este Equipamento?", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo SErrorSExcluirEquipamento

                      
        'remove a linha
       
        MSHFlexGrid.TextMatrix(txtLinhaGrid, 0) = vbNullString
        MSHFlexGrid.TextMatrix(txtLinhaGrid, 1) = vbNullString
        MSHFlexGrid.TextMatrix(txtLinhaGrid, 2) = vbNullString
        MSHFlexGrid.TextMatrix(txtLinhaGrid, 3) = vbNullString
        MSHFlexGrid.TextMatrix(txtLinhaGrid, 4) = vbNullString
        MSHFlexGrid.TextMatrix(txtLinhaGrid, 5) = vbNullString
        MSHFlexGrid.TextMatrix(txtLinhaGrid, 6) = vbNullString
        MSHFlexGrid.TextMatrix(txtLinhaGrid, 7) = vbNullString

        FrameLançarEquipamentos.Visible = False
        
SErrorSExcluirEquipamento:
        S_EndOFMessage

End Sub
Private Sub SToSave()
             On Error GoTo ErrorSToSave


             If LabelOrdemServico.Caption <> vbNullString Then
                   S_ErroBox "Ordem de Serviço Propria já cadastrada." & vbCrLf & _
                             "Não pode ser alterada.", _
                             "Faça uma nova O.S. Propria.", _
                             "Validação de Campo..."
                    Exit Sub
             End If
             
             CnnConexao.BeginTrans
          
             With rstOrdemServicoPropria
                       If Trim(LabelOrdemServico.Caption) = vbNullString Or LabelOrdemServico.Caption = "00" Then
                          .AddNew
                       Else
                          .Find "ID_OrdemServico=" & LabelOrdemServico.Caption
                          If Not .EOF Then
                                    If MsgBox("Ordem de Serviço Própria já Cadastrada!" & vbCrLf & _
                                       "Deseja realmente alterar?", _
                                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                       "Pedido de Alteração.") = vbNo Then GoTo GoSToSave
                                    End If
                           End If
                           
                           !ID_Empresa = EmpresaID
                           !ID_Orçamento = IIf(txtIDOrcamento.Text = vbNullString, Null, txtIDOrcamento.Text)
                           !Contrato = IIf(txtContrato.Text = vbNullString, Null, txtContrato.Text)
                           !Cliente = IIf(txtCliente.Text = vbNullString, Null, txtCliente.Text)
                           !Obra = IIf(txtObra.Text = vbNullString, Null, txtObra.Text)
                           !FlagOSPropria = True
                           !FlagLiberado = False
                           !Elaborado = pUsuarioLogado
                           !DataCadastro = Date
                           .Update
                           .Requery
                           Let IdOS = CnnConexao.Execute("Select max(ID_OrdemServico) From Eventos_OrdemServico")(0).Value
                           LabelOrdemServico.Caption = IdOS
               End With
                   
               With MSHFlexGrid
                    For CountFor = 1 To .Rows - 1
                        If Trim(.TextMatrix(CountFor, 0)) <> vbNullString Then
                               .Col = 1
                               .Row = CountFor
                               'If .CellBackColor = vbGreen Then
                                      CnnConexao.Execute "Insert into Eventos_OrdemServicoItens (ID_Empresa, ID_OrdemServico, ID_Equipamento, Codigo, Descricao, Patrimonio, Quantidade, Observacao, DataCadastro) " & _
                                                         "Values " & _
                                                         "(" & EmpresaID & ", " & IdOS & ", " & .TextMatrix(CountFor, 0) & ", '" & .TextMatrix(CountFor, 1) & "', '" & F_ChangerAccent(.TextMatrix(CountFor, 2)) & "', '" & .TextMatrix(CountFor, 3) & "', " & .TextMatrix(CountFor, 4) & ", '" & .TextMatrix(CountFor, 5) & "', '" & Date & "')"
                                      CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set FlagManutencao = True " & _
                                                         " where Patrimonio = '" & .TextMatrix(CountFor, 3) & "'"
                               'End If
                         End If
                     Next
               End With
               
               CnnConexao.CommitTrans
               
               rstOrdemServicoPropria.MoveLast
               SToLoad
               
               MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
    
    S_EndOFMessage
GoSToSave:
          Exit Sub
          
ErrorSToSave:
          CnnConexao.RollbackTrans
          
          S_ErroBox "Erro ao gerar a OS propria. Dados incompativeis.", _
                    "Há informações fora do padrão ou campos em branco.", _
                    "OS Propria Não Gravada."
End Sub
Private Sub SToNew()
       
        On Error GoTo errGoSToNew
        
        S_Message "Limpando campos para novas entradas..."
        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        LabelOrdemServico.Caption = vbNullString
        STituloGrade
        txtContrato.SetFocus
        
errGoSToNew:
        S_EndOFMessage
End Sub
Private Sub StoNewEquipamentos()
        txtEquipamento.Text = vbNullString
        txtDescricao.Text = vbNullString
        ComboPatrimonios.Text = vbNullString
        ComboPatrimonios.id = 0
        txtQuantidade.Text = vbNullString
        txtObservacaoEquipamento.Text = vbNullString
End Sub
Private Sub SToReport()
       
       If LabelOrdemServico.Caption = vbNullString Then Exit Sub
       
       S_Message "Carregando View do Relatório..."
       Sleep 3000
        
       If rstOrdemServicoPropria.RecordCount > 0 Then rstOrdemServicoPropria.MoveFirst
       rstOrdemServicoPropria.Find "ID_OrdemServico = " & LabelOrdemServico.Caption
       If Not rstOrdemServicoPropria.EOF Then
                        Dim CountTable As Long

                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptOrdemServicoPropria.rpt")

                        Set pCrystalDatabase = pCrystalReport.DataBase
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = "{Eventos_OrdemServico.FlagExclusao}=False " & _
                                                                " and {Eventos_OrdemServico.ID_OrdemServico} = " & LabelOrdemServico.Caption & _
                                                                " and {Eventos_OrdemServico.ID_OrdemServico} = " & LabelOrdemServico.Caption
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
Private Sub SToSearch()
      
        With ToolsSensitiveSearchCadastros
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "OrdemServicoPropria"
             .Show
        End With
        S_EndOFMessage
End Sub

Private Sub MSHFlexGrid_Click()
         On Error GoTo ErrorDblClick
        
        With FrameLançarEquipamentos
                .Visible = True
                .Top = 2520
                .BackColor = RGB(72, 61, 139)
        End With
        With MSHFlexGrid
             .Col = 0
             If .Text = "" Then Exit Sub
             txtLinhaGrid.Text = .Row
             txtIDEquipamento.Text = .TextMatrix(.Row, 0)
             txtEquipamento.Text = .TextMatrix(.Row, 1)
             txtDescricao.Text = .TextMatrix(.Row, 2)
             ComboPatrimonios.Text = .TextMatrix(.Row, 3)
             txtQuantidade.Text = .TextMatrix(.Row, 4)
             txtObservacao.Text = .TextMatrix(.Row, 5)
             txtEquipamento.SetFocus
        End With
        

ErrorDblClick:
        S_EndOFMessage
  
End Sub


Private Sub txtCliente_GotFocus()
        With txtCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObra.SetFocus
End Sub

Private Sub txtCliente_LostFocus()
        txtCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtContrato_GotFocus()
        With txtContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SCarregaDadosContrato
End Sub

Private Sub txtContrato_LostFocus()
         txtContrato.BackColor = IniColorLostFocus
End Sub



Private Sub txtObra_GotFocus()
         With txtObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtObra_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtObservacao.SetFocus
End Sub

Private Sub txtObra_LostFocus()
         txtObra.BackColor = IniColorLostFocus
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
                    .Col = 1: .SetFocus
                End With
        End If
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub




Private Sub txtObservacaoEquipamento_GotFocus()
        With txtObservacaoEquipamento
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObservacaoEquipamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(10).SetFocus
End Sub

Private Sub txtEquipamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If txtEquipamento.Text <> vbNullString Then SDadosEquipamento    ' SDadosProdutos
           
        End If
End Sub

Private Sub txtEquipamento_LostFocus()
         txtEquipamento.BackColor = IniColorLostFocus
End Sub


Private Sub TxtQuantidade_GotFocus()
         With txtQuantidade
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtQuantidade.Text = vbNullString Then txtQuantidade.Text = 1
            txtObservacaoEquipamento.SetFocus
            
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
              KeyAscii = 0
        End If
End Sub

Private Sub TxtQuantidade_LostFocus()
            txtQuantidade.BackColor = IniColorLostFocus
End Sub

Private Sub vrtAutomatico_Change()
        On Error Resume Next
        If Trim(vrtAutomatico.Text) <> vbNullString Then
                 LabelOrdemServico.Caption = vrtAutomatico.Text
                 With rstOrdemServicoPropria
                      If .RecordCount > 0 Then .MoveFirst
                         .Find "ID_OrdemServico =" & vrtAutomatico.Text
                         If Not .EOF Then SToLoad
                 End With
         End If

        S_EndOFMessage
End Sub
