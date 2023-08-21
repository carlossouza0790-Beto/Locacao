VERSION 5.00
Object = "{AEA70AA8-B35D-11D4-AC39-90B64FC10000}#1.0#0"; "mciconmenu.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.MDIForm HBSLoc 
   BackColor       =   &H00FFFFFF&
   Caption         =   "HBS-LOC L.18.2.1"
   ClientHeight    =   9825
   ClientLeft      =   60
   ClientTop       =   630
   ClientWidth     =   11280
   Icon            =   "MDI_HBSLoc.frx":0000
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin prjmciconmenu.mciconmenu mciMenu 
      Left            =   2640
      Top             =   960
      _ExtentX        =   1058
      _ExtentY        =   1058
      HighlightCheckedItems=   0   'False
      TickIconIndex   =   0
   End
   Begin VB.PictureBox picBackdrop 
      Align           =   1  'Align Top
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      Height          =   3240
      Left            =   0
      ScaleHeight     =   3180
      ScaleWidth      =   11220
      TabIndex        =   0
      Top             =   2280
      Visible         =   0   'False
      Width           =   11280
      Begin VB.PictureBox piclogo 
         Height          =   375
         Left            =   0
         Picture         =   "MDI_HBSLoc.frx":3AFA
         ScaleHeight     =   315
         ScaleWidth      =   20190
         TabIndex        =   6
         Top             =   0
         Visible         =   0   'False
         Width           =   20250
      End
      Begin VB.PictureBox picOriginal 
         AutoSize        =   -1  'True
         BorderStyle     =   0  'None
         Height          =   5730
         Left            =   0
         ScaleHeight     =   5730
         ScaleWidth      =   15030
         TabIndex        =   2
         Top             =   360
         Width           =   15030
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
   Begin MSComctlLib.StatusBar StatusBarMDI 
      Align           =   2  'Align Bottom
      Height          =   390
      Left            =   0
      TabIndex        =   3
      Top             =   9435
      Width           =   11280
      _ExtentX        =   19897
      _ExtentY        =   688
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
            TextSave        =   "21/08/2023"
            Object.ToolTipText     =   "Data do dia..."
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "20:20"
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
   Begin MSComDlg.CommonDialog diaCaminhos 
      Left            =   2760
      Top             =   1560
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
      Width           =   11280
      _ExtentX        =   19897
      _ExtentY        =   1482
      ButtonWidth     =   2196
      ButtonHeight    =   1429
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaPrincipal"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   17
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Clientes"
            Key             =   "keyClientes"
            Object.ToolTipText     =   "Cadastro de clientes"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Obras"
            Key             =   "keyObras"
            Object.ToolTipText     =   "Cadastro de Obras"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Equipamentos"
            Key             =   "keyProdutos"
            Object.ToolTipText     =   "Cadastro de Equipamentos"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Acessórios"
            Key             =   "keyAcessorios"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Contratos"
            Key             =   "keyPedidos"
            Object.ToolTipText     =   "Lançamento de Contratos"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Renovação"
            Key             =   "KeyRenovacao"
            Object.ToolTipText     =   "Renovação de Contratos"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Orcamentos"
            Key             =   "keyOrcamentos"
            Object.ToolTipText     =   "Orçamento de Equipamentos"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "NFe"
            Key             =   "keyNFe"
            Object.ToolTipText     =   "Emissão de NFe"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Receitas"
            Key             =   "keyReceitas"
            Object.ToolTipText     =   "Contas a Receber"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Despesas"
            Key             =   "keyDespesas"
            Object.ToolTipText     =   "Contas a Pagar"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            ImageIndex      =   9
            Style           =   3
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keySair"
            Object.ToolTipText     =   "Permite sair do Sistema"
            ImageIndex      =   12
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox PictureBanner 
      Align           =   1  'Align Top
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      Height          =   1440
      Left            =   0
      ScaleHeight     =   1380
      ScaleWidth      =   11220
      TabIndex        =   5
      Top             =   840
      Visible         =   0   'False
      Width           =   11280
      Begin MSComctlLib.ImageList imaPrincipal 
         Left            =   4320
         Top             =   240
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   32
         ImageHeight     =   32
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   15
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":8E96
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":940E
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":95DB
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":9862
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":9DA9
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":A0A1
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":A5D3
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":ABDB
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":AD5F
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":AEEB
               Key             =   ""
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":B410
               Key             =   ""
            EndProperty
            BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":B533
               Key             =   ""
            EndProperty
            BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":B656
               Key             =   ""
            EndProperty
            BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":BAC9
               Key             =   ""
            EndProperty
            BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "MDI_HBSLoc.frx":BF81
               Key             =   ""
            EndProperty
         EndProperty
      End
   End
   Begin VB.Menu Menu_Empresas 
      Caption         =   "&Empresa"
   End
   Begin VB.Menu Menu_Cadastros 
      Caption         =   "Cadastros"
      Begin VB.Menu Menu_Clientes 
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
      Begin VB.Menu Menu_Equipamentos1 
         Caption         =   "Equipamentos"
         Begin VB.Menu Cadastro_Equipamentos 
            Caption         =   "Equipamentos"
         End
         Begin VB.Menu Cadastro_Acessorios 
            Caption         =   "Acessórios do Equipamento"
         End
         Begin VB.Menu Cadastro_Pecas 
            Caption         =   "Peças"
         End
         Begin VB.Menu Cadastro_LocaisEstoque 
            Caption         =   "Locais do Estoque"
            Visible         =   0   'False
         End
         Begin VB.Menu Menu070 
            Caption         =   "-"
         End
      End
      Begin VB.Menu Menu04 
         Caption         =   "-"
      End
      Begin VB.Menu Cadastro_Furos 
         Caption         =   "Furos"
      End
      Begin VB.Menu Menu041 
         Caption         =   "-"
      End
      Begin VB.Menu Cadastro_Obras 
         Caption         =   "Obras"
      End
      Begin VB.Menu Menu07 
         Caption         =   "-"
      End
      Begin VB.Menu Cadastro_Telemarketing 
         Caption         =   "Telemarketing"
         Visible         =   0   'False
      End
      Begin VB.Menu Menu_07A 
         Caption         =   "-"
         Visible         =   0   'False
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
         Begin VB.Menu Tabela_Marcas 
            Caption         =   "Marcas de Equipamentos"
         End
         Begin VB.Menu Menu11 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_CFOP 
            Caption         =   "Tabela de CFOP - Código Fiscal de Operação"
            Visible         =   0   'False
         End
         Begin VB.Menu Menu13 
            Caption         =   "-"
            Visible         =   0   'False
         End
         Begin VB.Menu Tabela_LinhaProduto 
            Caption         =   "Tabela de Linha de Equipamento"
         End
         Begin VB.Menu Tabela_MotivosTelemarketing 
            Caption         =   "Tabela de Motivos - Telemarketing"
            Visible         =   0   'False
         End
         Begin VB.Menu Menu17 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_NaturezaOperacao 
            Caption         =   "Tabela Natureza de Operação"
         End
         Begin VB.Menu Menu18 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_Depositos 
            Caption         =   "Tabela de Depositos"
         End
         Begin VB.Menu Menu19 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_FormaPagamento 
            Caption         =   "Tabela de Formas de Pagamento"
         End
         Begin VB.Menu Menu201 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_TipoCliente 
            Caption         =   "Tabela Tipo de Cliente"
         End
         Begin VB.Menu Menu20 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_TipoDocumento 
            Caption         =   "Tabela Tipo de Documento"
         End
         Begin VB.Menu Menu21 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_TipoProduto 
            Caption         =   "Tabela de Tipo de Equipamento"
         End
         Begin VB.Menu Menu22 
            Caption         =   "-"
         End
         Begin VB.Menu Tabela_StatusPatrimonio 
            Caption         =   "Tabela Status Patrimonio"
         End
      End
   End
   Begin VB.Menu Menu_Compras 
      Caption         =   "Compras"
      Visible         =   0   'False
      Begin VB.Menu Eve_Compra 
         Caption         =   "Pedido de Compra"
      End
   End
   Begin VB.Menu Menu_Eventos 
      Caption         =   "&Vendas"
      Begin VB.Menu Vendas_Orcamento 
         Caption         =   "Contratos"
      End
      Begin VB.Menu Menu_Vendas01 
         Caption         =   "-"
      End
      Begin VB.Menu Vendas_PedidosVenda 
         Caption         =   "Pedidos de Venda"
         Visible         =   0   'False
      End
      Begin VB.Menu Menu_Vendas01A 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Menu_Equipamentos 
         Caption         =   "Orçamento de Equipamentos"
         Begin VB.Menu Orcamentos_Equipamento 
            Caption         =   "Orçamento Simplificado"
         End
         Begin VB.Menu Menu_Vendas021 
            Caption         =   "-"
         End
         Begin VB.Menu Orcamentos_EquipamentoCompleto 
            Caption         =   "Orçamento Completo"
         End
      End
      Begin VB.Menu Menu_Vendas02 
         Caption         =   "-"
      End
      Begin VB.Menu Orcamentos_Servicos 
         Caption         =   "Orçamento de Manutenção"
      End
      Begin VB.Menu Menu_Vendas03 
         Caption         =   "-"
      End
      Begin VB.Menu Orcamentos_Furos 
         Caption         =   "Orçamento de Furos"
      End
      Begin VB.Menu Menu_Vendas04 
         Caption         =   "-"
      End
      Begin VB.Menu Vendas_Termos 
         Caption         =   "Emissão de Termos"
      End
   End
   Begin VB.Menu Eventos_Devolucoes 
      Caption         =   "Eventos"
      Begin VB.Menu Eventos_DevolucoesParciais 
         Caption         =   "Devoluções Parciais"
      End
      Begin VB.Menu Devolucao_01 
         Caption         =   "-"
      End
      Begin VB.Menu Eventos_SubstituicaoEquipamentos 
         Caption         =   "Substituição de Equipamentos"
      End
      Begin VB.Menu Devolucao_02 
         Caption         =   "-"
      End
      Begin VB.Menu Eventos_LiberacaoEquipamentos 
         Caption         =   "Liberação de Equipamentos"
      End
      Begin VB.Menu Devolucao_03 
         Caption         =   "-"
      End
      Begin VB.Menu Eventos_OrdemServico 
         Caption         =   "Ordem de Serviço"
      End
      Begin VB.Menu Devolucao_04 
         Caption         =   "-"
      End
      Begin VB.Menu Eventos_OrdemServicoPropria 
         Caption         =   "Ordem de Serviço Propria"
         Visible         =   0   'False
      End
      Begin VB.Menu Devolucao_05 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Eventos_Roterizacao 
         Caption         =   "Roterização de Pedidos"
         Visible         =   0   'False
      End
      Begin VB.Menu Devolucao_06 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Eventos_OcorrenciasPatrimonios 
         Caption         =   "Ocorrências em Patrimônios"
      End
      Begin VB.Menu Devolucao_07 
         Caption         =   "-"
      End
      Begin VB.Menu Eventos_OrdemServicoInterna 
         Caption         =   "Ordem de Serviço Interna"
      End
   End
   Begin VB.Menu Eve_Estoque 
      Caption         =   "&Estoque"
      Enabled         =   0   'False
      Visible         =   0   'False
      Begin VB.Menu Estoque_EntradaPecas 
         Caption         =   "Entrada de Peças"
      End
      Begin VB.Menu Estoque_Linha1 
         Caption         =   "-"
      End
      Begin VB.Menu Estoque_SaidaPecas 
         Caption         =   "Saida de Peças"
      End
   End
   Begin VB.Menu Manutencao 
      Caption         =   "&Manutenção"
      Begin VB.Menu Manutencao_OSPropria 
         Caption         =   "Ordem de Serviço Própria"
         Visible         =   0   'False
      End
      Begin VB.Menu Linha01 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Manutencao_OSTerceiros 
         Caption         =   "Ordem de Serviço de Terceiros"
      End
      Begin VB.Menu Linha02 
         Caption         =   "-"
      End
      Begin VB.Menu Manutencao_Mecanicos 
         Caption         =   "Mecânicos"
      End
      Begin VB.Menu Linha03 
         Caption         =   "-"
      End
      Begin VB.Menu Manutencao_Pecas 
         Caption         =   "Peças"
      End
      Begin VB.Menu Linha04 
         Caption         =   "-"
      End
      Begin VB.Menu Manutencao_Serviços 
         Caption         =   "Serviços"
      End
      Begin VB.Menu Linha05 
         Caption         =   "-"
      End
      Begin VB.Menu Menu_Estoque 
         Caption         =   "Estoque"
         Begin VB.Menu Manutencao_PedidoCompra 
            Caption         =   "Pedidos de Compra"
         End
         Begin VB.Menu Linha_001 
            Caption         =   "-"
         End
         Begin VB.Menu Manutencao_EntradaManual 
            Caption         =   "Entrada no Estoque Manual"
         End
         Begin VB.Menu Linha111 
            Caption         =   "-"
         End
         Begin VB.Menu Manutencao_EntradaXML 
            Caption         =   "Entrada no Estoque XML"
         End
         Begin VB.Menu Linha07 
            Caption         =   "-"
         End
         Begin VB.Menu Manutencao_AjusteEstoque 
            Caption         =   "Ajuste de Estoque"
         End
      End
      Begin VB.Menu Linha06 
         Caption         =   "-"
      End
      Begin VB.Menu Manutencao_Relatorios 
         Caption         =   "Relatorios de Manutenção"
      End
   End
   Begin VB.Menu Consultas 
      Caption         =   "&Consultas"
      Begin VB.Menu Consultas_Contratos 
         Caption         =   "Contratos"
      End
      Begin VB.Menu Consulta01 
         Caption         =   "-"
      End
      Begin VB.Menu Consultas_Patrimonios 
         Caption         =   "Patrimonios"
      End
      Begin VB.Menu Consulta02 
         Caption         =   "-"
      End
      Begin VB.Menu Consulta_ContasAReceber 
         Caption         =   "Contas a Receber"
      End
      Begin VB.Menu Consulta03 
         Caption         =   "-"
      End
      Begin VB.Menu Consulta_ContasAPagar 
         Caption         =   "Contas a Pagar"
      End
      Begin VB.Menu Consulta04 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Consulta_FaturasEmitidas 
         Caption         =   "Faturas Emitidas"
         Visible         =   0   'False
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
         Caption         =   "Nota Fiscal Eletronica"
      End
   End
   Begin VB.Menu Evento_Estoque 
      Caption         =   "Es&toque"
      Visible         =   0   'False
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
   Begin VB.Menu Menu_Telemarketing 
      Caption         =   "T&elemarketing"
      Visible         =   0   'False
      Begin VB.Menu Telemarketing_Contatos 
         Caption         =   "Contatos"
      End
      Begin VB.Menu Telemarketing_01 
         Caption         =   "-"
      End
      Begin VB.Menu Telemarketing_Agendamento 
         Caption         =   "Agendamento"
      End
      Begin VB.Menu Telemarketing_02 
         Caption         =   "-"
      End
      Begin VB.Menu Telemarketing_PorCliente 
         Caption         =   "Agendamento por Vendedor"
      End
      Begin VB.Menu Telemarketing_03 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Telemarketing_PorRepresentante 
         Caption         =   "Agendamento por Representante"
         Visible         =   0   'False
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
         Caption         =   "Controle de Cheques Emitidos"
         Visible         =   0   'False
      End
      Begin VB.Menu Financeiro02 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Fin_ControleChequeRecebidos 
         Caption         =   "Controle de Cheques Recebidos"
         Visible         =   0   'False
      End
      Begin VB.Menu Financeiro021 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Financeiro_Recibos 
         Caption         =   "Recibos"
      End
      Begin VB.Menu Financeiro_Linha01 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Menu_Boletos 
         Caption         =   "Boletos"
      End
      Begin VB.Menu Menu_BoletosRecebidos 
         Caption         =   "Boletos Recebidos"
      End
      Begin VB.Menu Financeiro_Linha02 
         Caption         =   "-"
      End
      Begin VB.Menu Menu_ArquivoRetorno 
         Caption         =   "Arquivo Retorno"
         Visible         =   0   'False
      End
      Begin VB.Menu Financeiro_Linha03 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Financeiro_PainelEmpresario 
         Caption         =   "Painel do Empresário"
      End
      Begin VB.Menu Financeiro_AvisosFinanceiros 
         Caption         =   "Avisos Financeiros"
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
      Begin VB.Menu Rel_Manutencao 
         Caption         =   "Relatorios de Manutenção"
      End
      Begin VB.Menu Rel_Telemarketing 
         Caption         =   "Relatorios de Telemarketing"
         Visible         =   0   'False
      End
      Begin VB.Menu rel03 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu rel_Graficos 
         Caption         =   "Graficos"
         Visible         =   0   'False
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
         Visible         =   0   'False
      End
      Begin VB.Menu Ferramentas_PesquisaSensivelAvancada 
         Caption         =   "Pesquisa Sensível Avançada"
         Visible         =   0   'False
      End
      Begin VB.Menu Fer07 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Fer_ArquivosContabilidade 
         Caption         =   "Arquivos para Contabilidade"
         Visible         =   0   'False
      End
      Begin VB.Menu Fer08 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu Fer_ManutencaoTecnica 
         Caption         =   "Manutenção Interna"
         Begin VB.Menu Fer_AtualizacaoContrato 
            Caption         =   "Atualização Contrato"
         End
         Begin VB.Menu Tools_01 
            Caption         =   "-"
         End
         Begin VB.Menu Fer_ReabrirContrato 
            Caption         =   "Reabrir Contrato"
         End
         Begin VB.Menu Fer_AtualizacaoClientes 
            Caption         =   "Atualização Clientes"
            Visible         =   0   'False
         End
         Begin VB.Menu Tools_02 
            Caption         =   "-"
            Visible         =   0   'False
         End
         Begin VB.Menu Tools_LiberarPatrimonio 
            Caption         =   "Liberar Patrimonio"
         End
         Begin VB.Menu Tools_03 
            Caption         =   "-"
         End
         Begin VB.Menu Fer_CargaMobile 
            Caption         =   "Carga Sistema Mobile"
         End
         Begin VB.Menu Tools_04 
            Caption         =   "-"
            Visible         =   0   'False
         End
         Begin VB.Menu Fer_ImportarDados 
            Caption         =   "Importar Dados"
            Visible         =   0   'False
         End
      End
   End
   Begin VB.Menu Menu_Sair 
      Caption         =   "&Sair"
   End
End
Attribute VB_Name = "HBSLoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
   Dim fso As New FileSystemObject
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
        CadastroClientes.Show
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

Private Sub Cadastro_Furos_Click()
        Vendas_CadastroFuros.Show
End Sub

Private Sub Cadastro_GruposSubGrupos_Click()
        Cadastro_GruposSubGrupo.Show
End Sub

Private Sub Cadastro_Obras_Click()
        VendasObra.Show
End Sub

Private Sub Cadastro_Pecas_Click()
        CadastroPecas.Show
End Sub

Private Sub Cadastro_TabelaLinhaProdutos_Click()
         With TabelasGenericas
             .PassVarWhoTable = "Linha Produtos"
             .PassVarWhoSex = False
             .Show
        End With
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

Private Sub Cadastro_TabelaSituacaoOrcamento_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Situacao Orcamento"
             .PassVarWhoSex = True
             .Show
        End With
End Sub


Private Sub Cadastro_Transportadoras_Click()
        VendasTransportadora.Show
End Sub

Private Sub Cadastro_Vendedor_Click()
        VendasRepresentante.Show
End Sub

Private Sub Cadastros_CadastroClientes_Click()
       CadastroClientes.Show
End Sub

Private Sub Consulta_ContasAPagar_Click()
        ConsultaContasPagar.Show
End Sub

Private Sub Consulta_ContasAReceber_Click()
        ConsultaContasReceber.Show
End Sub

Private Sub Consulta_FaturasEmitidas_Click()
        ConsultaFaturasEmitidas.Show
End Sub

Private Sub Consultas_Contratos_Click()
        ConsultaContratos.Show
End Sub

Private Sub Consultas_Patrimonios_Click()
        ConsultaPatrimonios.Show
End Sub

Private Sub Estoque_EntradaPecas_Click()
        EventosEntradaEstoque.Show
End Sub


Private Sub Eventos_Click()
          VendasSubstituicaoEquipamentos.Show
End Sub

Private Sub Eventos_DevolucoesParciais_Click()
         If Not F_Password(IDUsuario, "Opcoes_28") Then
            MsgAcessoNegado
            Exit Sub
        End If
        VendasDevolucaoParcialEquipamentos.Show
End Sub

Private Sub Eventos_LiberacaoEquipamentos_Click()
        EventosEquipamentosEmManutencao.Show
End Sub

Private Sub Eventos_OcorrenciasPatrimonios_Click()
        EventosOcorrenciasPatrimonios.Show
End Sub

Private Sub Eventos_OrdemServico_Click()
        EventosOrdemServico.Show
End Sub

Private Sub Eventos_OrdemServicoInterna_Click()
        ManutencaoOSInterna.Show
End Sub

Private Sub Eventos_OrdemServicoPropria_Click()
        EventosOrdemServicoPropria.Show
End Sub

Private Sub Eventos_Roterizacao_Click()
        Eventos_ExportarPedidos.Show
End Sub

Private Sub Eventos_SubstituicaoEquipamentos_Click()
         If Not F_Password(IDUsuario, "Opcoes_29") Then
            MsgAcessoNegado
            Exit Sub
        End If
        VendasSubstituicaoEquipamentos.Show
End Sub


Private Sub Fatura_Faturar_Click()
        'If Not F_Password(IDUsuario, "Opcoes_30") Then
        '   MsgAcessoNegado
        '   Exit Sub
        'End If
        FaturamentoFaturar.Show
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

Private Sub Fatura_NotasFiscais_Click()
        If Not F_Password(IDUsuario, "Opcoes_31") Then
            MsgAcessoNegado
            Exit Sub
        End If
        FaturamentoNfe.Show
End Sub

Private Sub Fer_GruposUsuario_Click()
          ToolsPermissions.Show
End Sub

Private Sub Fer_Acessos_Click()
        If Not F_Password(IDUsuario, "Opcoes_94") Then
           MsgAcessoNegado
           Exit Sub
        End If
        ToolsPermissions.Show
End Sub

Private Sub Fer_AtualizacaoClientes_Click()
        'Atualiza_Produtos.Show
End Sub

Private Sub Fer_AtualizacaoContrato_Click()
        ToolsDataEncerramento.Show
End Sub

Private Sub Fer_CargaMobile_Click()
       'Eventos_CargaMobile.Show
       'If NomeUsuario = "HIBRIDUS" Then Tools_ImportarDados.Show
End Sub

Private Sub Fer_ImportarDados_Click()
        'Tools_ImportarDados.Show
End Sub

Private Sub Fer_ReabrirContrato_Click()
        If Not F_Password(IDUsuario, "Opcoes_98") Then
           MsgAcessoNegado
           Exit Sub
        End If
        ToolsReabrirContrato.Show
End Sub

Private Sub Ferramentas_Faturamento_Click()
        If Not F_Password(IDUsuario, "Opcoes_93") Then
           MsgAcessoNegado
           Exit Sub
        End If
        ToolsConfigurationsFaturamento.Show
End Sub

Private Sub Ferramentas_Pastas_Click()
        If Not F_Password(IDUsuario, "Opcoes_93") Then
           MsgAcessoNegado
           Exit Sub
        End If

        ToolsConfigurationsPaths.Show
End Sub
 

Private Sub Fin_ControleCheque_Click()
        If Not F_Password(IDUsuario, "Opcoes_37") Then
           MsgAcessoNegado
           Exit Sub
        End If
        FinanceiroControleCheques.Show
End Sub

Private Sub Fin_ControleChequeRecebidos_Click()
        FinanceiroControleChequesRecebidos.Show
End Sub

Private Sub Financeiro_AvisosFinanceiros_Click()
         If Not F_Password(IDUsuario, "Opcoes_95") Then
           MsgAcessoNegado
           Exit Sub
        End If
        EventosAvisosFinanceiros.Show
End Sub

Private Sub Financeiro_Despesas_Click()
        If Not F_Password(IDUsuario, "Opcoes_36") Then
           MsgAcessoNegado
           Exit Sub
        End If

        Let pFinanceiroOperation = False
        FinanceiroFinanceiro.Show
End Sub

Private Sub Financeiro_PainelEmpresario_Click()
        If Not F_Password(IDUsuario, "Opcoes_40") Then
           MsgAcessoNegado
           Exit Sub
        End If
        EventoPainelDoEmpresario.Show
End Sub

Private Sub Financeiro_Receitas_Click()
        If Not F_Password(IDUsuario, "Opcoes_35") Then
           MsgAcessoNegado
           Exit Sub
        End If
        Let pFinanceiroOperation = True
        FinanceiroFinanceiro.Show
End Sub

Private Sub Financeiro_Recibos_Click()
        EventosRecibos.Show
End Sub


Private Sub Manutencao_AjusteEstoque_Click()
        EventosAjusteEstoque.Show
End Sub

Private Sub Manutencao_EntradaManual_Click()
        EventosEntradaEstoque.Show
End Sub

Private Sub Manutencao_Mecanicos_Click()
        Cadastro_Mecanico.Show
End Sub

Private Sub Manutencao_OSTerceiros_Click()
        ManutencaoOSTerceiros.Show
End Sub

Private Sub Manutencao_Pecas_Click()
        CadastroPecas.Show
End Sub

Private Sub Manutencao_PedidoCompra_Click()
        ManutencaoPedidosCompra.Show
End Sub

Private Sub Manutencao_Serviços_Click()
        Cadastro_Servicos.Show
End Sub

Private Sub MDIForm_Initialize()
        IniColorGoFocus = vbYellow
        IniColorLostFocus = vbWhite
        
End Sub

Private Sub MDIForm_Load()
        Dim VerNum As String
        Dim resposta As Boolean
        
        resposta = F_TrocaLogo(F_ReadINI(App.Path & "\Inicializador.ini", "Path", "MainLogo"))
        Screen.MousePointer = vbHourglass
        Show
        'Fer07.Visible = False
        'Fer_ManutencaoTecnica.Visible = False
        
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
                    'ToolsRegister.Show
               Case "Path"
                    ToolsConfigurationsPaths.Show
                    Unload ToolsPasswords
                    Exit Sub
               Case Else
'                    Let PathLicenca = "C:\Windows\ADMF32.ini"
'                    If Dir(PathLicenca) = vbNullString Then
'                       ToolsRegister.Show
'                       S_LockAccessUser False
'                       GoTo GoLoad
'                    Else
'                       'S_ControleAcesso
'                    End If
        End Select
        
        DataDemo = "30/11/2023"
        If Format(Date, "yyyy/mm/dd") > Format(DataDemo, "yyyy/mm/dd") Then
           MsgBox "Problemas na configuração do sistema. Não consigo achar arquivo de configurações.", vbExclamation + vbOKOnly, "Problemas na configuração"
           End
        End If
        
        If DateDiff("d", Format(Date, "yyyy/mm/dd"), Format(DataDemo, "yyyy/mm/dd")) <= 5 Then
           MsgBox "Sua licença vencerá em " & DateDiff("d", Format(Date, "yyyy/mm/dd"), Format(DataDemo, "yyyy/mm/dd")) & " dia(s). Solicite atualização com o Suporte.", vbExclamation + vbOKOnly, "Solicite Atualização"
        End If
        
        
        Rem *** verifica se a aplicação já está instanciada, para evitar desperdício de conexão
        If App.PrevInstance Then
            S_ErroBox "A aplicação já se encontra aberta!", _
                      "O Usuário tentou executar novamente a aplicação, porém a mesma já se encontra carregada na memória.  Verifique na barra de tarefa do windows.", _
                      "Auto Execução"
            End
        ElseIf (Screen.Width / 15) < 800 And (Screen.Height / 15) < 600 Then
               S_ErroBox "Definição da resolução de monitor...", _
                         "Este Sistema não roda em vídeo com resolução menor que 800 X 600.  Vá em painel de controle-> Video-> Configurações-> Area da tela e modifique a resolução.", _
                         "Resolução do Monitor."
               End
        End If

        Rem *** Parametros do sistema
        S_Message "Estabelecendo configurações do arquivo de inicialização..."
                  If Dir$(App.Path & "\Inicializador.ini") = vbNullString Then
                     S_CreateIni
                  Else
                     S_LoadINI

                    HBSLoc.Enabled = True

                    Rem *** informações atualizadas no barra da tela principal
                    S_Message "Comprimentos do sistema para o usuário..."
                              S_Compliments
                              
                    S_Message "Estabelecendo a Versão do sistema..."
                              VerNum = CStr(App.Major) & "." & CStr(App.Minor) & "." & CStr(App.Revision)
                              HBSLoc.Caption = "Gestão de Locação de Equipamentos - HBS-LOC L." & VerNum

                     Rem *** verifica base de dados
                     Let lFoundDataBase = True
                     S_Message "Verifica a existencia da base dados"
                                Do While lFoundDataBase
                                            Let lFoundDataBase = False
                                            If Not F_IsFileExist(IniPathDataBase) Then
                                               If MsgBox("A Base de Dados não foi localizado no caminho atual. " & vbCrLf & "Deseja procurar rota alternativa ? ", _
                                                         vbInformation + vbYesNo, _
                                                         "Base de Dados e, rota Alternativa...") = vbYes Then

                                                  lFoundDataBase = F_LocationDatabase(fso.GetFolder(App.Path), "Locação.mdb")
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
                                            'CnnConexao.Open "Provider=Microsoft.Jet.OLEDB.12.0;Data Source=" & IniPathDataBase
                                            'CnnConexao.Open (" Provider=Microsoft.ACE.OLEDB.4.0;Data Source=http:\\172.107.166.245\Locacao.mdb")
                                Else
                                    End
                                End If
                    Rem ***
                    'ToolBarMenu.Buttons(9).Visible = F_VerificaParametro()
                    ToolsPasswords.Show
                    S_Configuracoes
                    S_EmpresaAtiva
                    Manutencao.Visible = FlagModuloManutencao
                    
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

Private Sub Menu_ArquivoRetorno_Click()
        'FinanceiroArquivoRetorno.Show
End Sub

Private Sub Menu_Boletos_Click()
        If Not F_Password(IDUsuario, "Opcoes_39") Then
                  MsgAcessoNegado
                   Exit Sub
          End If
        EventosBoletos.Show
End Sub

Private Sub Menu_BoletosRecebidos_Click()
        EventosBoletosRecebidos.Show
End Sub

Private Sub Menu_Empresas_Click()
         If Not F_Password(IDUsuario, "Opcoes_1") Then
            MsgAcessoNegado
         Else
            Cadastro_Empresas.Show
         End If
End Sub

Private Sub Menu_Sair_Click()
          SToExit
End Sub

Private Sub Menu_TrocarEmpresa_Click()
        pFlagPassword = True
        ToolsPasswords.Show
End Sub


Private Sub Orcamento_Equipamentos_Click()
        Orcamento_Equipamentos.Show
End Sub

Private Sub Orcamentos_Equipamento_Click()
        Orcamento_Equipamentos.Show
End Sub

Private Sub Orcamentos_EquipamentoCompleto_Click()
        Orcamento_EquipamentosCompleto.Show
End Sub

Private Sub Orcamentos_Equipamentos_Click()
        If Not F_Password(IDUsuario, "Opcoes_24") Then
           MsgAcessoNegado
            Exit Sub
        End If
        Orcamento_Equipamentos.Show
End Sub

Private Sub Orcamentos_Furos_Click()
        If Not F_Password(IDUsuario, "Opcoes_27") Then
           MsgAcessoNegado
           Exit Sub
        End If
        VendasOrcamentosFuros.Show
End Sub

Private Sub Orcamentos_Servicos_Click()
        If Not F_Password(IDUsuario, "Opcoes_26") Then
            MsgAcessoNegado
            Exit Sub
        End If
        Orcamento_Manutencao.Show
End Sub


Private Sub Produto_Produtos_Click()
        With VendasProdutos
             .PassVarWhoTable = "Produtos"
             .Show
        End With
End Sub

Private Sub Produto_TabelaLinhaDeProduto_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Linha de Produto"
             .PassVarWhoSex = True
             .Show
        End With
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

Private Sub Rel_Manutencao_Click()
         ReDim pToReportOption(0 To 1, 0 To 1)
        pToReportOption(0, 0) = "Manutenção": pToReportOption(0, 1) = 1
        S_ReportsFinanceiros "rptGerencial.rpt", "Manutenção", cOpcaoInDireta, IIf(Trim("1") = vbNullString, 0, "1")
End Sub

Private Sub Rel_Receitas_Click()
         ReDim pToReportOption(0 To 2, 0 To 2)
         pToReportOption(0, 0) = "ContasAReceber": pToReportOption(0, 1) = 1
         pToReportOption(1, 0) = "SubGrupo": pToReportOption(1, 1) = 1
         S_ReportsFinanceiros "Rel_FinanceiroContasAReceber.rpt", "Financeiro_Financas", cOpcaoInDireta, IIf(Trim("1") = vbNullString, 0, "1")
End Sub

Private Sub Rel_Telemarketing_Click()
          ReDim pToReportOption(0 To 1, 0 To 1)
          pToReportOption(0, 0) = "Telemarketing": pToReportOption(0, 1) = 1
          S_ReportsFinanceiros "Rel_TelemarketingEstatisticasOperador", "Movimento_Telemarketing", cOpcaoInDireta, IIf(Trim("1") = vbNullString, 0, "1")
End Sub

Private Sub StatusBarMDI_PanelDblClick(ByVal Panel As MSComctlLib.Panel)
        Select Case Panel.Index
               Case 3
                    Cadastro_Empresas.txtAutomatico.Text = EmpresaID
        End Select
End Sub

Private Sub Tab_NaturezaOperacao_Click()
        TabelaNaturezaOperacao.Show
End Sub


Private Sub Tabela_Bloqueios_Click()
        If Not F_Password(IDUsuario, "Opcoes_21") Then
            MsgAcessoNegado
            Exit Sub
        End If
        With TabelasGenericas
             .PassVarWhoTable = "Bloqueios"
             .PassVarWhoSex = False
             .Show
        End With
End Sub

Private Sub Tabela_CondicoesPagamento_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Condicoes de Pagamento"
             .PassVarWhoSex = True
             .Show
        End With
End Sub


Private Sub Tabela_Depositos_Click()
        If Not F_Password(IDUsuario, "Opcoes_19") Then
            MsgAcessoNegado
        Else
            With TabelasGenericas
                 .PassVarWhoTable = "Depositos"
                 .PassVarWhoSex = True
                 .Show
            End With
        End If
End Sub

Private Sub Tabela_FormaPagamento_Click()
        With TabelasGenericas
             .PassVarWhoTable = "FormaPagamentoFinanceiro"
             .PassVarWhoSex = False
             .Show
        End With
End Sub

Private Sub Tabela_LinhaProduto_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Linha Produtos"
             .PassVarWhoSex = False
             .Show
        End With
End Sub

Private Sub Tabela_Marcas_Click()
         If Not F_Password(IDUsuario, "Opcoes_19") Then
            MsgAcessoNegado
            Exit Sub
         End If
        
         With TabelasGenericas
             .PassVarWhoTable = "Marcas"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Tabela_MotivosTelemarketing_Click()
        If Not F_Password(IDUsuario, "Opcoes_22") Then
            MsgAcessoNegado
            Exit Sub
         End If
        With TabelasGenericas
             .PassVarWhoTable = "Motivos"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Tabela_SituacaoCliente_Click()
        If Not F_Password(IDUsuario, "Opcoes_21") Then
           MsgAcessoNegado
            Exit Sub
        End If
        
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

Private Sub Tabela_NaturezaOperacao_Click()
        If Not F_Password(IDUsuario, "Opcoes_16") Then
           MsgAcessoNegado
            Exit Sub
        End If
        TabelaNaturezaOperacao.Show
End Sub

Private Sub Tabela_StatusPatrimonio_Click()
       TabelaStatusPatrimonio.Show
End Sub

Private Sub Tabela_TipoCliente_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Tipo Cliente"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Tabela_TipoDocumento_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Tipo Documento"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Tabela_TipoProduto_Click()
        If Not F_Password(IDUsuario, "Opcoes_18") Then
           MsgAcessoNegado
            Exit Sub
        End If
        With TabelasGenericas
             .PassVarWhoTable = "Tipo de Produto"
             .PassVarWhoSex = True
             .Show
        End With
End Sub

Private Sub Telemarketing_Agendamento_Click()
        If Not F_Password(IDUsuario, "Opcoes_33") Then
           MsgAcessoNegado
            Exit Sub
        End If
        Movimento_TelemarketingAgenda.Show
End Sub

Private Sub Telemarketing_Contatos_Click()
       'MovimentoTelemarketingOperacao.Show
        If Not F_Password(IDUsuario, "Opcoes_32") Then
           MsgAcessoNegado
            Exit Sub
        End If
       
        Movimento_CadastroTelemarketing.Show
End Sub

Private Sub Telemarketing_PorCliente_Click()
        If Not F_Password(IDUsuario, "Opcoes_33") Then
           MsgAcessoNegado
            Exit Sub
        End If
        'Movimento_TelemarketingAgendamentoPorCliente.Show
        Movimento_TelemarketingAgendamentoPorRepresentante.Show
End Sub

Private Sub Telemarketing_PorRepresentante_Click()
        If Not F_Password(IDUsuario, "Opcoes_34") Then
           MsgAcessoNegado
            Exit Sub
        End If
        Movimento_TelemarketingAgendamentoPorRepresentante.Show
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keySair": SToExit
               Case "keyClientes": CadastroClientes.Show
               Case "keyObras": VendasObra.Show
               Case "keyProdutos": VendasProdutos.Show
               Case "keyAcessorios": VendasAcessoriosProdutos.Show
               Case "keyPedidos":  VendasOrcamentos.Show
               Case "keyOrcamentos"
                     If Not F_Password(IDUsuario, "Opcoes_24") Then
                        MsgAcessoNegado
                        Exit Sub
                     End If
                     Orcamento_EquipamentosCompleto.Show
              Case "KeyRenovacao"
                     VendasOrcamentosRenovacao.Show
              Case "keyNFe"
                     FaturamentoNfe.Show
               Case "keyReceitas"
                     If Not F_Password(IDUsuario, "Opcoes_35") Then
                            MsgAcessoNegado
                            Exit Sub
                     End If
                     Let pFinanceiroOperation = True: FinanceiroFinanceiro.Show
               Case "keyDespesas"
                     If Not F_Password(IDUsuario, "Opcoes_36") Then
                            MsgAcessoNegado
                            Exit Sub
                     End If
                    Let pFinanceiroOperation = False: FinanceiroFinanceiro.Show
'               Case "keyOrcamentoVenda": EventoOrcamentoVenda.Show
        End Select
End Sub

Private Sub Vendas_CadastroObras_Click()
        VendasObra.Show
End Sub

Private Sub Vendas_CadastroRepresentante_Click()
        VendasRepresentante.Show
End Sub

Private Sub Vendas_ClientesBloquear_Click()
        CadastroClientesBloqueio.Show
End Sub

Private Sub Tools_LiberarPatrimonio_Click()
        If Not F_Password(IDUsuario, "Opcoes_97") Then
            MsgAcessoNegado
            Exit Sub
        End If
        ToolsLiberarPatrimonio.Show
End Sub

Private Sub Vendas_Orcamento_Click()
        If Not F_Password(IDUsuario, "Opcoes_23") Then
           MsgAcessoNegado
           Exit Sub
        End If
        VendasOrcamentos.Show
End Sub


Private Sub Vendas_SubstituicaoEquipamentos_Click()
        VendasSubstituicaoEquipamentos.Show
End Sub

Private Sub Vendas_PedidosVenda_Click()
        VendasPedidosDeVenda.Show
End Sub

Private Sub Vendas_Termos_Click()
        EventosTermos.Show
End Sub
