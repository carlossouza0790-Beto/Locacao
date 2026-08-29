VERSION 5.00
Object = "{AEA70AA8-B35D-11D4-AC39-90B64FC10000}#1.0#0"; "mciconmenu.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.MDIForm GestaoEmpresarial 
   BackColor       =   &H00FFFFFF&
   Caption         =   "HBS LOCAÇÃO"
   ClientHeight    =   9240
   ClientLeft      =   60
   ClientTop       =   330
   ClientWidth     =   10680
   Icon            =   "MDI_GestaoEmpresarial.frx":0000
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin prjmciconmenu.mciconmenu mciMenu 
      Left            =   2160
      Top             =   5280
      _ExtentX        =   1058
      _ExtentY        =   1058
      HighlightCheckedItems=   0   'False
      TickIconIndex   =   0
   End
   Begin VB.PictureBox piclogo 
      Align           =   1  'Align Top
      Height          =   375
      Left            =   0
      Picture         =   "MDI_GestaoEmpresarial.frx":164A
      ScaleHeight     =   315
      ScaleWidth      =   10620
      TabIndex        =   6
      Top             =   6000
      Visible         =   0   'False
      Width           =   10680
   End
   Begin VB.PictureBox picBackdrop 
      Align           =   1  'Align Top
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      Height          =   1335
      Left            =   0
      Picture         =   "MDI_GestaoEmpresarial.frx":4B148
      ScaleHeight     =   1275
      ScaleWidth      =   10620
      TabIndex        =   0
      Top             =   6375
      Visible         =   0   'False
      Width           =   10680
      Begin VB.PictureBox picOriginal 
         AutoSize        =   -1  'True
         BorderStyle     =   0  'None
         Height          =   11520
         Left            =   0
         Picture         =   "MDI_GestaoEmpresarial.frx":5E93C
         ScaleHeight     =   11520
         ScaleWidth      =   20490
         TabIndex        =   2
         Top             =   120
         Width           =   20490
      End
      Begin VB.PictureBox picStretched 
         AutoRedraw      =   -1  'True
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   7260
         Left            =   5280
         ScaleHeight     =   7260
         ScaleWidth      =   4095
         TabIndex        =   1
         Top             =   240
         Width           =   4095
      End
   End
   Begin MSComctlLib.ImageList imaPrincipal 
      Left            =   1320
      Top             =   4920
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   12
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":72130
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":72584
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":728A0
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":72BBC
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":78E58
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":79734
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":7F358
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":7F674
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":7F990
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":7FE63
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":7FFC2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":D716C
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBarMDI 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   3
      Top             =   8985
      Width           =   10680
      _ExtentX        =   18838
      _ExtentY        =   450
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   5
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   2
            Object.Width           =   4048
            MinWidth        =   4057
            Object.ToolTipText     =   "Cumprimentos..."
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   6174
            MinWidth        =   6174
            Object.ToolTipText     =   "Nome do Usuário..."
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   14111
            MinWidth        =   14111
            Object.ToolTipText     =   "Processo em Atividade..."
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Object.Width           =   4410
            MinWidth        =   4410
            TextSave        =   "02/05/2013"
            Object.ToolTipText     =   "Data do dia..."
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "22:03"
            Object.ToolTipText     =   "Hora do Dia..."
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComctlLib.ImageList imaMenuAuxiliar 
      Left            =   1320
      Top             =   5520
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   37
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":12E316
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":12E632
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":12EF0E
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":12F22E
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":12F552
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":12F86E
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":12FB92
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":13046E
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":130792
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":130AB6
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":130DDA
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":133016
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":134CF2
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":135012
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":135332
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":137AE6
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":1383C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":13D9D6
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":13DCF2
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":13E9CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":13F2AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":13F5C6
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":13F8E2
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":13FBFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":1404DA
            Key             =   ""
         EndProperty
         BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":1407F6
            Key             =   ""
         EndProperty
         BeginProperty ListImage27 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":1410D2
            Key             =   ""
         EndProperty
         BeginProperty ListImage28 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":142896
            Key             =   ""
         EndProperty
         BeginProperty ListImage29 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":143172
            Key             =   ""
         EndProperty
         BeginProperty ListImage30 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":143A4E
            Key             =   ""
         EndProperty
         BeginProperty ListImage31 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":143D6A
            Key             =   ""
         EndProperty
         BeginProperty ListImage32 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":144646
            Key             =   ""
         EndProperty
         BeginProperty ListImage33 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":144F22
            Key             =   ""
         EndProperty
         BeginProperty ListImage34 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":145242
            Key             =   ""
         EndProperty
         BeginProperty ListImage35 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":145562
            Key             =   ""
         EndProperty
         BeginProperty ListImage36 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":145E3E
            Key             =   ""
         EndProperty
         BeginProperty ListImage37 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoEmpresarial.frx":14615A
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog diaCaminhos 
      Left            =   2880
      Top             =   5400
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   10680
      _ExtentX        =   18838
      _ExtentY        =   1482
      ButtonWidth     =   2196
      ButtonHeight    =   1429
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaPrincipal"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   11
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Clientes"
            Key             =   "keyClientes"
            Object.ToolTipText     =   "Cadastro de clientes"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Equipamentos"
            Key             =   "keyProdutos"
            Object.ToolTipText     =   "Cadastro de Produtos"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pedidos"
            Key             =   "keyPedidos"
            Object.ToolTipText     =   "Lançamento de Pedidos"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Orcamentos"
            Key             =   "keyOrcamentos"
            Object.ToolTipText     =   "Orçamento de Equipamentos"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Receitas"
            Key             =   "keyReceitas"
            Object.ToolTipText     =   "Contas a Receber"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Despesas"
            Key             =   "keyDespesas"
            Object.ToolTipText     =   "Contas a Pagar"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keySair"
            Object.ToolTipText     =   "Permite sair do Sistema"
            ImageIndex      =   10
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox PictureBanner 
      Align           =   1  'Align Top
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      Height          =   5160
      Left            =   0
      Picture         =   "MDI_GestaoEmpresarial.frx":146A36
      ScaleHeight     =   5100
      ScaleWidth      =   10620
      TabIndex        =   5
      Top             =   840
      Visible         =   0   'False
      Width           =   10680
   End
   Begin VB.Menu Menu_Empresas 
      Caption         =   "&Empresas"
   End
   Begin VB.Menu Menu_Cadastros 
      Caption         =   "Cadastros"
      Begin VB.Menu Cadastro_Clientes 
         Caption         =   "Clientes"
         Begin VB.Menu Cadastros_CadastroClientes 
            Caption         =   "Cadastro de Clientes"
         End
         Begin VB.Menu MenuClientes 
            Caption         =   "-"
         End
         Begin VB.Menu Cadastro_BloqueioClientes 
            Caption         =   "Bloquear / Desbloquear Cliente"
         End
      End
      Begin VB.Menu Menu01 
         Caption         =   "-"
      End
      Begin VB.Menu Cadastro_Fornecedores 
         Caption         =   "Fornecedores"
      End
      Begin VB.Menu Menu02 
         Caption         =   "-"
      End
      Begin VB.Menu Menu_Equipamentos 
         Caption         =   "Equipamentos"
         Begin VB.Menu Cadastro_Equipamentos 
            Caption         =   "Equipamentos"
         End
         Begin VB.Menu Cadastro_Acessorios 
            Caption         =   "Acessórios do Equipamento"
         End
         Begin VB.Menu Cadastro_LocaisEstoque 
            Caption         =   "Locais do Estoque"
         End
         Begin VB.Menu Menu070 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_UnidadeMedida 
            Caption         =   "Unidade de Medida"
         End
         Begin VB.Menu Tabela_ClassificacaoFiscal 
            Caption         =   "Tabela de Classificação Fiscal"
         End
         Begin VB.Menu Menu071 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_LinhaProduto 
            Caption         =   "Tabela de Linha de Produto"
         End
         Begin VB.Menu Tabela_TipoProduto 
            Caption         =   "Tabela de Tipo de Produto"
         End
      End
      Begin VB.Menu Menu04 
         Caption         =   "-"
      End
      Begin VB.Menu Cadastro_Obras 
         Caption         =   "Obras"
      End
      Begin VB.Menu Cadastro_MaoObra 
         Caption         =   "Mão de Obra "
      End
      Begin VB.Menu Menu07 
         Caption         =   "-"
      End
      Begin VB.Menu Cadastro_Vendedor 
         Caption         =   "Vendedor/Representante"
      End
      Begin VB.Menu Menu08 
         Caption         =   "-"
      End
      Begin VB.Menu Cadastro_Transportadoras 
         Caption         =   "Transportadoras"
      End
      Begin VB.Menu Menu09 
         Caption         =   "-"
      End
      Begin VB.Menu Cadastro_Bancos 
         Caption         =   "Bancos"
      End
      Begin VB.Menu Cadastro_GruposSubGrupos 
         Caption         =   "Grupos e SubGrupos "
      End
      Begin VB.Menu Cadastro_Tabelas 
         Caption         =   "Tabelas"
         Begin VB.Menu Tabelas_SitucaoObras 
            Caption         =   "Situação de Obras"
         End
         Begin VB.Menu Tabela_StatusClientes 
            Caption         =   "Status de Clientes"
         End
         Begin VB.Menu Tabela_StatusOrçamentos 
            Caption         =   "Status de Orçamentos"
         End
         Begin VB.Menu Menu10 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_Marcas 
            Caption         =   "Marcas de Equipamentos"
         End
         Begin VB.Menu Menu11 
            Caption         =   "-"
         End
         Begin VB.Menu Cadastro_TabelaRegimeTributario 
            Caption         =   "Tabela de Regime Tributário "
         End
         Begin VB.Menu Menu12 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_CFOP 
            Caption         =   "Tabela de CFOP - Código Fiscal de Operação"
         End
         Begin VB.Menu Menu13 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_TipoICMS 
            Caption         =   "Tabela do Tipo de ICMS"
         End
         Begin VB.Menu Tabela_TipoIPI 
            Caption         =   "Tabela do Tipo de IPI"
         End
         Begin VB.Menu Menu14 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_SituacaoOrcamento 
            Caption         =   "Tabela de Situação do Orçamento "
         End
         Begin VB.Menu Tabela_SituacaoCliente 
            Caption         =   "Tabela de Situação do Cliente "
         End
         Begin VB.Menu Menu15 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_Bloqueios 
            Caption         =   "Tabela de Bloqueios "
         End
         Begin VB.Menu Menu16 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_CondicoesPagamento 
            Caption         =   "Tabela de Condições de Pagamento"
         End
      End
   End
   Begin VB.Menu Menu_Compras 
      Caption         =   "&Compras"
      Begin VB.Menu Eve_Compra 
         Caption         =   "Pedido de Compra"
      End
   End
   Begin VB.Menu Menu_Eventos 
      Caption         =   "&Vendas"
      Begin VB.Menu Vendas_Orcamento 
         Caption         =   "Pedidos"
      End
      Begin VB.Menu Menu_Vendas01 
         Caption         =   "-"
      End
      Begin VB.Menu Orcamentos_Equipamentos 
         Caption         =   "Orçamento de Equipamentos"
      End
      Begin VB.Menu Menu_Vendas02 
         Caption         =   "-"
      End
      Begin VB.Menu Orcamentos_Servicos 
         Caption         =   "Orçamento de Manutenção"
      End
      Begin VB.Menu Cadastro_Produto 
         Caption         =   "Equipamentos"
         Visible         =   0   'False
         Begin VB.Menu Produto_Faixas 
            Caption         =   "Faixa Progressiva de Preços do Equipamento"
         End
         Begin VB.Menu Produtos_Linha01 
            Caption         =   "-"
         End
         Begin VB.Menu Eve_Reajustes 
            Caption         =   "Reajustes de Preços"
            Enabled         =   0   'False
            Visible         =   0   'False
         End
         Begin VB.Menu Eve_Promocao 
            Caption         =   "Produtos em Promoção"
            Visible         =   0   'False
         End
      End
      Begin VB.Menu Vendas_Linha02 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Vendas_Cadastro 
         Caption         =   "Cadastros / Tabelas"
         Visible         =   0   'False
         Begin VB.Menu Eve_Rotulo 
            Caption         =   "Rotulo de Entrega"
            Enabled         =   0   'False
         End
         Begin VB.Menu Cadastro_Linha02 
            Caption         =   "-"
         End
         Begin VB.Menu Tab_FaixaDesconto 
            Caption         =   "Tabela Faixa de Desconto"
         End
      End
   End
   Begin VB.Menu Eventos_Devolucoes 
      Caption         =   "Devoluções"
      Begin VB.Menu Eventos_DevolucoesParciais 
         Caption         =   "Devoluções Parciais"
      End
      Begin VB.Menu Devolucao_linha001 
         Caption         =   "-"
      End
      Begin VB.Menu Eventos_SubstituicaoEquipamentos 
         Caption         =   "Substituição de Equipamentos"
      End
   End
   Begin VB.Menu Eve_Faturamento 
      Caption         =   "&Faturamento"
      Begin VB.Menu Fatura_Faturar 
         Caption         =   "Faturar"
      End
      Begin VB.Menu Fatura_Linha03 
         Caption         =   "-"
      End
      Begin VB.Menu Fatura_NotasFiscais 
         Caption         =   "Notas Fiscais"
         Enabled         =   0   'False
      End
      Begin VB.Menu Eve_Cancelamento 
         Caption         =   "Cancelamento de Nota Fiscal"
         Enabled         =   0   'False
      End
      Begin VB.Menu Fatura_Linha01 
         Caption         =   "-"
      End
      Begin VB.Menu Fatura_ModeloNF 
         Caption         =   "Modelo de Notas Fiscais"
         Enabled         =   0   'False
      End
      Begin VB.Menu Fatura_SerieNF 
         Caption         =   "Série da Nota Fiscal"
         Enabled         =   0   'False
      End
      Begin VB.Menu Fatura_Linha04 
         Caption         =   "-"
      End
      Begin VB.Menu Fatura_ValoresImpostos 
         Caption         =   "Valores dos Impostos"
      End
      Begin VB.Menu Fatura_ConfiguraImpostos 
         Caption         =   "Configuração dos Impostos"
      End
      Begin VB.Menu Fatura_Linha05 
         Caption         =   "-"
      End
      Begin VB.Menu Fatura_TributacaoPorEstado 
         Caption         =   "Tabela de Tributação por Estado"
      End
      Begin VB.Menu Fatura_TabelaCarimbos 
         Caption         =   "Tabela de Carimbos"
      End
   End
   Begin VB.Menu Evento_Estoque 
      Caption         =   "Es&toque"
      Begin VB.Menu Estoque_ManutencaoEstoque 
         Caption         =   "Manutenção no Estoque"
      End
      Begin VB.Menu Estoque_CancelamentoEstoque 
         Caption         =   "Cancelamento de Movimentação Manual ao Estoque"
      End
      Begin VB.Menu Estoque_Linha01 
         Caption         =   "-"
      End
      Begin VB.Menu Estoque_MovimentacaoEstoque 
         Caption         =   "Movimentação do Estoque"
         Enabled         =   0   'False
      End
   End
   Begin VB.Menu Menu_Financeiro 
      Caption         =   "F&inanceiro"
      Begin VB.Menu Financeiro_Receitas 
         Caption         =   "Contas a Receber (Receitas)"
      End
      Begin VB.Menu Financeiro_Despesas 
         Caption         =   "Contas a Pagar (Despesas)"
      End
      Begin VB.Menu Financeiro01 
         Caption         =   "-"
      End
      Begin VB.Menu Fin_ControleCheque 
         Caption         =   "Controle de Cheques"
      End
      Begin VB.Menu Financeiro02 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Financeiro_Duplicatas 
         Caption         =   "Duplicatas"
         Visible         =   0   'False
      End
      Begin VB.Menu Financeiro_Linha01 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Financeiro_Tabelas 
         Caption         =   "Tabelas"
         Visible         =   0   'False
         Begin VB.Menu Financeiro_TabelaTipoDeDocumento 
            Caption         =   "Tipo de Documento"
         End
      End
   End
   Begin VB.Menu Menu_Relatorios 
      Caption         =   "&Relatórios"
      Begin VB.Menu Rel_Gerenciais 
         Caption         =   "Relatorios Gerenciais"
      End
      Begin VB.Menu rel00 
         Caption         =   "-"
      End
      Begin VB.Menu Rel_Receitas 
         Caption         =   "Relatorios de Receitas "
      End
      Begin VB.Menu rel01 
         Caption         =   "-"
      End
      Begin VB.Menu Rel_Despesas 
         Caption         =   "Relatorios de Despesas"
      End
      Begin VB.Menu rel02 
         Caption         =   "-"
      End
      Begin VB.Menu rel_Graficos 
         Caption         =   "Graficos"
      End
   End
   Begin VB.Menu Menu_Ferramentas 
      Caption         =   "Ferra&mentas"
      Begin VB.Menu Fer_EnvioEmail 
         Caption         =   "Envio de email"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu fer10 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Fer_Configuracao 
         Caption         =   "Configuração do Sistema"
         Begin VB.Menu Ferramentas_Pastas 
            Caption         =   "Configuração de Pastas (path)"
         End
         Begin VB.Menu Ferramentas_Ambiente 
            Caption         =   "Configuração de Ambiente"
         End
         Begin VB.Menu Ferramentas_Registros 
            Caption         =   "Configuração de Registros"
         End
         Begin VB.Menu Ferramentas_Email 
            Caption         =   "Configuração de e-mail"
         End
         Begin VB.Menu Ferramentas_Faturamento 
            Caption         =   "Configuração de Faturamento"
         End
      End
      Begin VB.Menu Fer01 
         Caption         =   "-"
      End
      Begin VB.Menu Fer_Acessos 
         Caption         =   "Configuração de Acessos"
      End
      Begin VB.Menu Fer06 
         Caption         =   "-"
      End
      Begin VB.Menu Ferramentas_PesquisaSensivel 
         Caption         =   "Pesquisa Sensivel"
      End
      Begin VB.Menu Ferramentas_PesquisaSensivelAvancada 
         Caption         =   "Pesquisa Sensível Avançada"
      End
      Begin VB.Menu Fer07 
         Caption         =   "-"
      End
      Begin VB.Menu Fer_ManutencaoTecnica 
         Caption         =   "Manutenção Técnica"
         Begin VB.Menu Fer_MenuPainel 
            Caption         =   "Painel de Configuração Interna"
         End
         Begin VB.Menu Fer_TransferenciasArquivos 
            Caption         =   "Transferencias de arquivos"
         End
      End
   End
   Begin VB.Menu Menu_Sair 
      Caption         =   "&Sair"
   End
End
Attribute VB_Name = "GestaoEmpresarial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
Dim FSO As New FileSystemObject
Dim PathLicenca As String
Dim lFoundDataBase As Boolean

Private Sub SToExit()
          Unload Me
End Sub

Private Sub Cad_Bancos_Click()
         CadastroBancos.Show
End Sub

Private Sub Cad_Componentes_Click()
        With VendasProdutos
             .PassVarWhoTable = "Componentes"
             .Show
        End With
End Sub

Private Sub Cad_Fornecedor_Click()
        CadastroFornecedor.Show
End Sub

Private Sub Cad_GruposSubGrupo_Click()
        VendasGruposSubGrupo.Show
End Sub

Private Sub Cad_Transportadoras_Click()
         VendasTransportadora.Show
End Sub

Private Sub Cadastro_Acessorios_Click()
        With VendasAcessoriosProdutos
             .PassVarWhoTable = "Acessorios"
             .Show
        End With
End Sub

Private Sub Cadastro_Bancos_Click()
        CadastroBancos.Show
End Sub

Private Sub Cadastro_BloqueioClientes_Click()
        VendasClientesBloqueio.Show
End Sub

Private Sub Cadastro_Clientes_Click()
        VendasClientes.Show
End Sub

Private Sub Cadastro_Esquipamentos_Click()
        With VendasProdutos
             .PassVarWhoTable = "Produtos"
             .Show
        End With
End Sub

Private Sub Cadastro_Equipamentos_Click()
        With VendasProdutos
             .PassVarWhoTable = "Produtos"
             .Show
        End With
End Sub

Private Sub Cadastro_Fornecedores_Click()
        Cadastro_Fornecedor.Show
End Sub



Private Sub Cadastro_GruposSubGrupos_Click()
        Cadastro_GruposSubGrupo.Show
End Sub

Private Sub Cadastro_LocaisEstoque_Click()
         VendasProdutoLocalEstoque.Show
End Sub

Private Sub Cadastro_MaoObra_Click()
         VendasMaoDeObra.Show
End Sub

Private Sub Cadastro_TabelaBloqueios_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Bloqueios"
             .PassVarWhoSex = False
             .Show
        End With
End Sub

Private Sub Cadastro_Obras_Click()
        VendasObra.Show
End Sub

Private Sub Cadastro_TabelaRegimeTributario_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Regime Tributario"
             .PassVarWhoSex = False
             .Show
        End With
End Sub

Private Sub Cadastro_TabelaSituacaoCliente_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Situacao Cliente"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Cadastro_TabelaSituacaoObra_Click()
        With TabelasGenericas
             .PassVarWhoTable = "SituacaoObra"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Cadastro_TabelaSituacaoOrcamento_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Situacao Orcamento"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Cadastro_TabelaTipoFrete_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Tipo de Frete"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Cadastro_TabelaTipoICMS_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Tipo de ICMS"
             .PassVarWhoSex = False
             .Show
        End With
End Sub

Private Sub Cadastro_TabelaTipoIPI_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Tipo de IPI"
             .PassVarWhoSex = False
             .Show
        End With
End Sub

Private Sub Cadastro_TabelaViaTransporte_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Tipo de Transporte"
             .PassVarWhoSex = False
             .Show
        End With
End Sub

Private Sub Cadastro_Transportadoras_Click()
        VendasTransportadora.Show
End Sub

Private Sub Estoque_CadastroFornecedor_Click()
        FinanceiroFornecedor.Show
End Sub

Private Sub Estoque_CadastroLocalEstoque_Click()
        VendasProdutoLocalEstoque.Show
End Sub

Private Sub Cadastro_Vendedor_Click()
        VendasRepresentante.Show
End Sub

Private Sub Cadastros_CadastroClientes_Click()
       VendasClientes.Show
End Sub

Private Sub Estoque_CancelamentoEstoque_Click()
        EstoqueCancelamentoMovimentacao.Show
End Sub

Private Sub Estoque_ManutencaoEstoque_Click()
        Estoque.Show
End Sub

Private Sub Estoque_MovimentacaoEstoque_Click()
        EventoMovimentacaoEstoque.Show
End Sub

Private Sub Eve_Compra_Click()
        EventoCompras.Show
End Sub

Private Sub Eve_Orcamento_Click()

End Sub

Private Sub Eve_Promocao_Click()
        VendasProdutosPromocao.Show
End Sub

Private Sub Eve_Rotulo_Click()
           EventoRotulo.Show
End Sub

Private Sub Eventos_Click()
          VendasSubstituicaoEquipamentos.Show
End Sub

Private Sub Eventos_DevolucoesParciais_Click()
        VendasDevolucaoEquipamentos.Show
End Sub

Private Sub Eventos_SubstituicaoEquipamentos_Click()
        VendasSubstituicaoEquipamentos.Show
End Sub

Private Sub Fatura_ConfiguraImpostos_Click()
        FaturamentoConfiguracaoDosImpostos.Show
End Sub

Private Sub Fatura_Faturar_Click()
        FaturamentoFaturar.Show
End Sub

Private Sub Fatura_ModeloNF_Click()
        FaturamentoModeloNF.Show
End Sub

Private Sub Fatura_SerieNF_Click()
        FaturamentoSerieNF.Show
End Sub

Private Sub Fatura_TabelaCondicoesPagamento_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Condicoes de Pagamento"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Fatura_TabelaFormaPagamento_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Forma de Pagamento"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Fatura_TributacaoPorEstado_Click()
        FaturamentoTabelaTributacaoPorEstado.Show
End Sub

Private Sub Fatura_ValoresImpostos_Click()
        FaturamentoValorImpostos.Show
End Sub

Private Sub Fer_Backup_Click()
          ToolsBackupNero.Show
End Sub

Private Sub Fer_CompactacaoBase_Click()
          ToolsCompactaBase.Show
End Sub

Private Sub Fer_GruposUsuario_Click()
          ToolsPermissions.Show
End Sub

Private Sub Fer_Acessos_Click()
        ToolsPermissions.Show
End Sub

Private Sub Fer_MenuPainel_Click()
        ToolsFerramentas.Show
End Sub

Private Sub Fer_Otimizacao_Click()
          ToolsOtimizacaoDatabase.Show
End Sub

Private Sub Fer_TransferenciasArquivos_Click()
        ToolsTransferencias.Show
End Sub

Private Sub Ferramentas_Ambiente_Click()
        ToolsConfigurationsEnvironment.Show
End Sub

Private Sub Ferramentas_Calculadora_Click()
        ToolsCalculadora.Show
End Sub

Private Sub Ferramentas_Contrato_Click()
        ToolsConfigurationsContrato.Show
End Sub

Private Sub Ferramentas_Email_Click()
        ToolsConfigurationsEmail.Show
End Sub

Private Sub Ferramentas_Faturamento_Click()
        ToolsConfigurationsFaturamento.Show
End Sub

Private Sub Ferramentas_Pastas_Click()
        ToolsConfigurationsPaths.Show
End Sub
 
Private Sub Ferramentas_PesquisaSensivel_Click()
        ToolsSensitiveSearch.Show
End Sub

Private Sub Ferramentas_PesquisaSensivelAvancada_Click()
        ToolsSensitiveSearchAdvanced.Show
End Sub

Private Sub Ferramentas_Registros_Click()
        ToolsConfigurationsRegister.Show
End Sub

Private Sub Fin_ControleCheque_Click()
          FinanceiroControleCheques.Show
End Sub

Private Sub Fin_Despesas_Click()
          Let FlagCPR = False
          FinanceiroContas.Show
End Sub

Private Sub Fin_Receitas_Click()
          Let FlagCPR = True
          FinanceiroContas.Show
End Sub

Private Sub Financeiro_CadastroBancos_Click()
        FinanceiroBancos.Show
End Sub

Private Sub Financeiro_Despesas_Click()
        Let pFinanceiroOperation = False
        FinanceiroFinanceiro.Show
End Sub

Private Sub Financeiro_Receitas_Click()
        Let pFinanceiroOperation = True
        FinanceiroFinanceiro.Show
End Sub

Private Sub Financeiro_TabelaTipoDeDocumento_Click()
        TabelaTipoDeDocumento.Show
End Sub

Private Sub MDIForm_Activate()
'        'logomarca
'        If Dir$(IniPathMainLogo) <> vbNullString Then
'           picOriginal.Picture = LoadPicture(IniPathMainLogo)
'           MDIForm_Resize
'        Else
'           picOriginal.Picture = LoadPicture()
'        End If
End Sub

Private Sub MDIForm_Initialize()
        'ToolsPasswords.Show
        IniColorGoFocus = vbYellow
        IniColorLostFocus = vbWhite
End Sub

Private Sub MDIForm_Load()
        Dim VerNum As String
        Dim HDSerialNumber As String
        Dim DataDemo As String

        Screen.MousePointer = vbHourglass
        Show
        
        'Estado normal da janela principal
        Fer06.Visible = False
        Fer_ManutencaoTecnica.Visible = False
        
        'If IniToShowApresentation Then SplashApresentacao.Show
                
        Rem *** Verificando tipo de acesso ***
        Let pFlagPassword = False
        Select Case Command
               Case "Manutenção"
                    Fer06.Visible = True
                    Fer_ManutencaoTecnica.Visible = True
               Case "Licença"
                    ToolsLicencaDeUso.Show
                    Exit Sub
               Case "Registrar"
                    ToolsRegister.Show
               Case "Path"
                    ToolsConfigurationsPaths.Show
                    Unload ToolsPasswords
                    Exit Sub
               Case "Configurar"
                    ToolsConfigurations.Show
                    Exit Sub
               Case Else
                    Let PathLicenca = "C:\Windows\ADMF32.ini"
                    If Dir(PathLicenca) = vbNullString Then
                       ToolsRegister.Show
                       S_LockAccessUser False
                       GoTo GoLoad
                    Else
                       'S_ControleAcesso
                    End If
        End Select
        Rem *******************************************
        DataDemo = "20/07/2013"
        If Format(Date, "yyyy/mm/dd") > Format(DataDemo, "yyyy/mm/dd") Then
           MsgBox "Problemas na configuração do sistema. Não consigo achar arquivo de configurações.", vbExclamation + vbOKOnly, "Problemas na configuração"
           End
        End If
        
        Rem *** verifica se a aplicação já está instanciada, para evitar desperdício de conexão
        If App.PrevInstance Then
            S_ErroBox "A aplicação já se encontra aberta!", _
                      "O Usuário tentou executar novamente a aplicação, porém a mesma já se encontrada carrega na memória.  Verifique na barra de tarefa do windows.", _
                      "Auto Execução"
            End
        ElseIf (Screen.Width / 15) < 800 And (Screen.Height / 15) < 600 Then
               S_ErroBox "Definição da resolução de monitor...", _
                         "Este Sistema não roda em vídeo com resolução menor que 800 X 600.  Vá em painel de controle-> Video-> Configurações-> Area da tela e modifique a resolução.", _
                         "Resolução do Monitor."
               End
        End If
        Rem ***

        Rem *** Parametros do sistema
        S_Message "Estabelecendo configurações do arquivo de inicialização..."
                  If Dir$(App.Path & "\Inicializador.ini") = vbNullString Then
                     S_CreateIni
                  Else
                     S_LoadINI

                    If IniToShowApresentation Then SplashApresentacao.ShowSplash
                    GestaoEmpresarial.Enabled = True

                    Rem *** informações atualizadas no barra da tela principal
                    S_Message "Comprimentos do sistema para o usuário..."
                              S_Compliments
                              
                    S_Message "Estabelecendo a Versão do sistema..."
                              VerNum = CStr(App.Major) & "." & CStr(App.Minor) & "." & CStr(App.Revision)
                              GestaoEmpresarial.Caption = "Gestão de Locação de Equipamentos - Versão " & VerNum

                     Rem *** verifica base de dados
                     Let lFoundDataBase = True
                     S_Message "Verifica a existencia da base dados"
                                Do While lFoundDataBase
                                            Let lFoundDataBase = False
                                            If Not F_IsFileExist(IniPathDataBase) Then
                                               If MsgBox("A Base de Dados não foi localizado no caminho atual. " & vbCrLf & "Deseja procurar rota alternativa ? ", _
                                                         vbInformation + vbYesNo, _
                                                         "Base de Dados e, rota Alternativa...") = vbYes Then

                                                  lFoundDataBase = F_LocationDatabase(FSO.GetFolder(App.Path), "Locação.mdb")
                                                  If Not lFoundDataBase Then
                                                     If MsgBox("Não foi localizado a base no módulo automatico, deseja informar manualmente?", _
                                                               vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                                               "Pedido de operação manual!") = vbYes Then
                                                               
                                                               Dim FlagFeito As Boolean
                                                               Do While True
                                                                        IniPathDataBase = InputBox("Informe o caminho onde localiza-se o banco de dados, assim como o nome da base. ex.:C:\windows\Locação.mdb", _
                                                                                                 "Localização manual da base de dados", App.Path)
                                                                        If Trim(IniPathDataBase) <> vbNullString Then
                                                                           If Dir$(IniPathDataBase) = vbNullString Then
                                                                              If MsgBox("Não existe o banco de dados no caminho indicado.  Deseja tentar novamente?", vbYesNo + vbInformation, "Localização manual da base de dados") = vbNo Then
                                                                                 Let FlagFeito = False
                                                                                 Exit Do
                                                                              End If
                                                                           End If
                                                                        End If
                                                               Loop
                                                               If FlagFeito Then
                                                                  S_WriteINI App.Path & "\Inicializador.ini", "Path", "DataBase", IniPathDataBase
                                                               Else
                                                                  S_ErroBox "Infelizmente não possível localizar a base de dados automaticamente como manualmente.", _
                                                                            "O Sistema sera encerrando por falta de comunicação com o banco de dados. Informe ao seu suporte.", _
                                                                            "Sem comunicação com banco de dados."
                                                                  End
                                                               End If
                                                  End If
                                               End If
                                            End If
                                            End If
                                Loop

                                If F_IsFileExist(IniPathDataBase) Then
                                   S_Message "Estabelecendo conexão com o servidor de dados..."
                                             Set CnnConexao = New ADODB.Connection
                                             CnnConexao.CursorLocation = adUseClient
                                             CnnConexao.Mode = adModeUnknown
                                             CnnConexao.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & IniPathDataBase
                                Else
                                    End
                                End If
                    Rem ***

                    ToolsPasswords.Show
                    
                    S_EmpresaAtiva
             End If

GoLoad:
        S_EndOFMessage
End Sub

Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        Dim aForm As Form
        On Error GoTo err_MDIForm

        If MsgBox("Deseja Realmente Sair do Sistema?", vbInformation + vbYesNo, "Sair do Sistema...") = vbYes Then
           For Each aForm In Forms
               Unload aForm
           Next
           CnnConexao.Close
           Set CnnConexao = Nothing

           Cancel = False
        Else
           Cancel = True
        End If

err_MDIForm:
           Exit Sub
End Sub

Private Sub MDIForm_Resize()
         On Error Resume Next
         If Not pImagemCarregada Then
            pImagemCarregada = True
            picStretched.Move 0, 0, ScaleWidth, ScaleHeight
            picStretched.PaintPicture picOriginal, (picStretched.Width / 2) - (picOriginal.Width / 2), (picStretched.Height / 2) - (picOriginal.Height / 2), picOriginal.ScaleWidth, picOriginal.ScaleHeight
            Picture = picStretched.Image
         End If
End Sub

Private Sub Menu_Empresas_Click()
           Cadastro_Empresas.Show
End Sub

Private Sub Menu_Sair_Click()
          SToExit
End Sub

Private Sub Fatura_TabelaCarimbos_Click()
        FaturamentoTabelaCarimbos.Show
End Sub

Private Sub Fatura_TabelaCFOP_Click()
        FaturamentoTabelaCFOP.Show
End Sub

Private Sub Menu_TrocarEmpresa_Click()
        pFlagPassword = True
        ToolsPasswords.Show
End Sub

Private Sub Produto_CadastroLocal_Click()
        VendasProdutoLocalEstoque.Show
End Sub

Private Sub Orcamento_Equipamentos_Click()
        Orcamento_Equipamentos.Show
End Sub

Private Sub Orcamentos_Equipamentos_Click()
        Orcamento_Equipamentos.Show
End Sub

Private Sub Orcamentos_Servicos_Click()
        Orcamento_Manutencao.Show
End Sub

Private Sub Produto_Faixas_Click()
        VendasProdutosFaixas.Show
End Sub

Private Sub Produto_Produtos_Click()
        With VendasProdutos
             .PassVarWhoTable = "Produtos"
             .Show
        End With
End Sub

Private Sub Produto_TabelaClassificaoFiscal_Click()
        VendasProdutosClassificacaoFiscal.Show
End Sub

Private Sub Produto_TabelaLinhaDeProduto_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Linha de Produto"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Produto_TabelaUnidadeDeMedidas_Click()
        VendasTabelaUnidadeDeMedidas.Show
End Sub

Private Sub Produtos_TabelaTipoDeEmbalagem_Click()
        VendasTabelaTipoDeEmbalagem.Show
End Sub

Private Sub Rel_Despesas_Click()
        ReDim pToReportOption(0 To 2, 0 To 2)
        pToReportOption(0, 0) = "ContasAPagar": pToReportOption(0, 1) = 1
        pToReportOption(1, 0) = "SubGrupo": pToReportOption(1, 1) = 1
        S_ReportsFinanceiros "Rel_FinanceiroContasAPagar.rpt", "Financeiro_Financas", cOpcaoInDireta, IIf(Trim("1") = vbNullString, 0, "1")
End Sub

Private Sub Rel_Gerenciais_Click()
        ReDim pToReportOption(0 To 1, 0 To 1)
        pToReportOption(0, 0) = "Gerencial": pToReportOption(0, 1) = 1
        S_ReportsFinanceiros "rptGerencial.rpt", "Gerencial", cOpcaoInDireta, IIf(Trim("1") = vbNullString, 0, "1")
End Sub

Private Sub rel_Graficos_Click()
         ReDim pToReportOption(0 To 2, 0 To 2)
         pToReportOption(0, 0) = "Graficos": pToReportOption(0, 1) = 1
         S_ReportsFinanceiros "Rel_Grafico.rpt", "Financeiro_Financas", cOpcaoInDireta, IIf(Trim("1") = vbNullString, 0, "1")
End Sub

Private Sub Rel_Receitas_Click()
         ReDim pToReportOption(0 To 2, 0 To 2)
         pToReportOption(0, 0) = "ContasAReceber": pToReportOption(0, 1) = 1
         pToReportOption(1, 0) = "SubGrupo": pToReportOption(1, 1) = 1
         S_ReportsFinanceiros "Rel_FinanceiroContasAReceber.rpt", "Financeiro_Financas", cOpcaoInDireta, IIf(Trim("1") = vbNullString, 0, "1")
End Sub

Private Sub StatusBarMDI_PanelDblClick(ByVal Panel As MSComctlLib.Panel)
        Select Case Panel.Index
               Case 3
                    Cadastro_Empresas.txtAutomatico.Text = EmpresaID
        End Select
End Sub

Private Sub Tab_Cep_Click()
        TabelaCep.Show
End Sub

Private Sub Tab_ClassificacaoFiscal_Click()
        VendasProdutosClassificacaoFiscal.Show
End Sub

Private Sub Tab_CondicoesPagamento_Click()
        TabelaCondicoesPagamento.Show
End Sub

Private Sub Tab_FaixaDesconto_Click()
        TabelaFaixaDesconto.Show
End Sub

Private Sub Tab_Feriados_Click()
        TabelaFeriados.Show
End Sub

Private Sub Tab_FormaPagamento_Click()
        TabelaFormaPagamento.Show
End Sub

Private Sub Tab_IndicadorOcorrencia_Click()
        TabelaIndicadorOcorrencia.Show
End Sub

Private Sub Tab_IndicadorOcorrenciaRetorno_Click()
        TabelaIndicadorOcorrenciaRetorno.Show
End Sub

Private Sub Tab_InstrucoesCobranca_Click()
        TabelaInstrucaoCobranca.Show
End Sub

Private Sub Tab_MotivoRejeicao_Click()
        TabelaMotivoRejeicao.Show
End Sub

Private Sub Tab_NaturezaOperacao_Click()
        TabelaNaturezaOperacao.Show
End Sub

Private Sub Tab_Prazo_Click()
          TabelaPrazo.Show
End Sub

Private Sub Tab_SituacaoTributaria_Click()
        TabelaSituacaoTributaria.Show
End Sub

Private Sub Tab_Status_Click()
          TabelaStatus.Show
End Sub

Private Sub Tab_PadraoLancamento_Click()
        TabelaPadraoLancamento.Show
End Sub

Private Sub Tab_TipoCarteira_Click()
        TabelaTipoCarteira.Show
End Sub

Private Sub Tab_TipoMoeda_Click()
        TabelaTipoMoeda.Show
End Sub

Private Sub Tabela_Bloqueios_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Bloqueios"
             .PassVarWhoSex = False
             .Show
        End With
End Sub

Private Sub Tabela_CFOP_Click()
        FaturamentoTabelaCFOP.Show
End Sub

Private Sub Tabela_ClassificacaoFiscal_Click()
        VendasProdutosClassificacaoFiscal.Show
End Sub

Private Sub Tabela_CondicoesPagamento_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Condicoes de Pagamento"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Tabela_LinhaProduto_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Linha de Produto"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Tabela_Marcas_Click()
         With TabelasGenericas
             .PassVarWhoTable = "Marcas"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Tabela_SituacaoCliente_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Situacao Cliente"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Tabela_SituacaoOrcamento_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Situacao Orcamento"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Tabela_TipoICMS_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Tipo de ICMS"
             .PassVarWhoSex = False
             .Show
        End With
End Sub

Private Sub Tabela_TipoIPI_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Tipo de IPI"
             .PassVarWhoSex = False
             .Show
        End With
End Sub

Private Sub Tabela_TipoProduto_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Tipo de Produto"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Tabela_UnidadeMedida_Click()
        VendasTabelaUnidadeDeMedidas.Show
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keySair": SToExit
               Case "keyClientes": VendasClientes.Show
               Case "keyProdutos"
                    With VendasProdutos
                        .PassVarWhoTable = "Produtos"
                        .Show
                    End With
               Case "keyPedidos": VendasOrcamentos.Show
               Case "keyOrcamentos": Orcamento_Equipamentos.Show
               Case "keyReceitas": Let pFinanceiroOperation = True: FinanceiroFinanceiro.Show
               Case "keyDespesas": Let pFinanceiroOperation = False: FinanceiroFinanceiro.Show
'               Case "keyOrcamentoVenda": EventoOrcamentoVenda.Show
        End Select
End Sub

'Private Sub Cadastro_Clientes_Click()
'        VendasClientes.Show
'End Sub

Private Sub Vendas_CadastroContratos_Click()
        VendasContratos.Show
End Sub

Private Sub Vendas_CadastroMaoDeObra_Click()
        VendasMaoDeObra.Show
End Sub

Private Sub Vendas_CadastroObras_Click()
        VendasObra.Show
End Sub

Private Sub Vendas_CadastroRepresentante_Click()
        VendasRepresentante.Show
End Sub

Private Sub Vendas_ClientesBloquear_Click()
        VendasClientesBloqueio.Show
End Sub

Private Sub Vendas_Orcamento_Click()
        VendasOrcamentos.Show
End Sub


Private Sub Vendas_TabelaCondicoesPagamento_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Condicoes de Pagamento"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Vendas_SubstituicaoEquipamentos_Click()
        VendasSubstituicaoEquipamentos.Show
End Sub
