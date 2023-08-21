VERSION 5.00
Object = "{AEA70AA8-B35D-11D4-AC39-90B64FC10000}#1.0#0"; "mciconmenu.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.MDIForm GestaoLocadora 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Gestão Empresárial"
   ClientHeight    =   7095
   ClientLeft      =   60
   ClientTop       =   630
   ClientWidth     =   13020
   Icon            =   "MDI_GestaoLocadora.frx":0000
   LinkTopic       =   "MDIForm1"
   LockControls    =   -1  'True
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.PictureBox picBackdrop 
      Align           =   1  'Align Top
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      Height          =   1335
      Left            =   0
      ScaleHeight     =   1275
      ScaleWidth      =   12960
      TabIndex        =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   13020
      Begin VB.PictureBox picOriginal 
         AutoSize        =   -1  'True
         BorderStyle     =   0  'None
         Height          =   8760
         Left            =   0
         Picture         =   "MDI_GestaoLocadora.frx":030A
         ScaleHeight     =   8760
         ScaleWidth      =   12810
         TabIndex        =   2
         Top             =   0
         Width           =   12810
         Begin mccommandv102.mcroundbutton mcroundbuttonMenuPrincipal 
            Height          =   615
            Left            =   240
            TabIndex        =   4
            Top             =   120
            Width           =   1095
            _ExtentX        =   1931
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
            Picture         =   "MDI_GestaoLocadora.frx":67C1
            BackColor       =   14215660
         End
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
   Begin prjmciconmenu.mciconmenu mciMenu 
      Left            =   2160
      Top             =   5280
      _ExtentX        =   1058
      _ExtentY        =   1058
      HighlightCheckedItems=   0   'False
      TickIconIndex   =   0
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
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":6C94
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":70E8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":7404
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":7720
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":D9BC
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":E298
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":13EBC
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":141D8
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":144F4
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBarMDI 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   3
      Top             =   6840
      Width           =   13020
      _ExtentX        =   22966
      _ExtentY        =   450
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   5
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   2
            Object.Width           =   2302
            MinWidth        =   2293
            Object.ToolTipText     =   "Cumprimentos..."
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   4410
            MinWidth        =   4410
            Object.ToolTipText     =   "Nome do Usuário..."
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   8819
            MinWidth        =   8819
            Object.ToolTipText     =   "Processo em Atividade..."
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
            TextSave        =   "28/11/2006"
            Object.ToolTipText     =   "Data do dia..."
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "11:20"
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
            Picture         =   "MDI_GestaoLocadora.frx":149C7
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":14CE3
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":155BF
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":158DF
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":15C03
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":15F1F
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":16243
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":16B1F
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":16E43
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":17167
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":1748B
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":196C7
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":1B3A3
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":1B6C3
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":1B9E3
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":1E197
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":1EA73
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":24087
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":243A3
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":2507F
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":2595B
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":25C77
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":25F93
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":262AF
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":26B8B
            Key             =   ""
         EndProperty
         BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":26EA7
            Key             =   ""
         EndProperty
         BeginProperty ListImage27 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":27783
            Key             =   ""
         EndProperty
         BeginProperty ListImage28 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":28F47
            Key             =   ""
         EndProperty
         BeginProperty ListImage29 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":29823
            Key             =   ""
         EndProperty
         BeginProperty ListImage30 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":2A0FF
            Key             =   ""
         EndProperty
         BeginProperty ListImage31 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":2A41B
            Key             =   ""
         EndProperty
         BeginProperty ListImage32 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":2ACF7
            Key             =   ""
         EndProperty
         BeginProperty ListImage33 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":2B5D3
            Key             =   ""
         EndProperty
         BeginProperty ListImage34 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":2B8F3
            Key             =   ""
         EndProperty
         BeginProperty ListImage35 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":2BC13
            Key             =   ""
         EndProperty
         BeginProperty ListImage36 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":2C4EF
            Key             =   ""
         EndProperty
         BeginProperty ListImage37 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDI_GestaoLocadora.frx":2C80B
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
   Begin VB.Menu Menu_Empresas 
      Caption         =   "&Empresas"
   End
   Begin VB.Menu Menu_Cadastros 
      Caption         =   "&Cadastros"
      Begin VB.Menu Cadastro_Clientes 
         Caption         =   "Clientes"
      End
      Begin VB.Menu Cadastro_Fornecedor 
         Caption         =   "Fornecedores"
      End
      Begin VB.Menu Cadastro_Linha01 
         Caption         =   "-"
      End
      Begin VB.Menu Cadastro_Filmes 
         Caption         =   "Filmes"
      End
      Begin VB.Menu Cadastro_Produtos 
         Caption         =   "Produtos"
      End
      Begin VB.Menu Cadastro_Linha02 
         Caption         =   "-"
      End
      Begin VB.Menu Cad_GruposSubGrupo 
         Caption         =   "Grupos e SubGrupos"
      End
   End
   Begin VB.Menu Tabela_Tabela 
      Caption         =   "Tabelas Auxiliares"
      Begin VB.Menu Tabela_Categorias 
         Caption         =   "Categorias"
      End
      Begin VB.Menu Tabela_Generos 
         Caption         =   "Generos"
      End
      Begin VB.Menu Tabelas_Midias 
         Caption         =   "Mídias"
      End
      Begin VB.Menu Tabela_Linha01 
         Caption         =   "-"
      End
      Begin VB.Menu Tabela_AutorDiretor 
         Caption         =   "Autores / Diretores"
      End
      Begin VB.Menu Tabela_Produtora 
         Caption         =   "Produtora"
      End
   End
   Begin VB.Menu Evento_Estoque 
      Caption         =   "Es&toque"
      Begin VB.Menu Estoque_ManutencaoEstoque 
         Caption         =   "Manutenção no Estoque"
      End
      Begin VB.Menu Estoque_Linha01 
         Caption         =   "-"
      End
      Begin VB.Menu Estoque_MovimentacaoEstoque 
         Caption         =   "Movimentação do Estoque"
         Enabled         =   0   'False
      End
      Begin VB.Menu Estoque_Linha02 
         Caption         =   "-"
      End
      Begin VB.Menu Estoque_Cadastros 
         Caption         =   "Cadastros / Tabelas"
         Begin VB.Menu Estoque_CadastroFornecedor 
            Caption         =   "Cadastro de Fornecedor"
         End
      End
   End
   Begin VB.Menu Menu_Financeiro 
      Caption         =   "F&inanceiro"
      Begin VB.Menu Financeiro_Movimento 
         Caption         =   "Movimento"
         Begin VB.Menu Financeiro_Receitas 
            Caption         =   "Contas a Receber (Receitas)"
         End
         Begin VB.Menu Financeiro_Despesas 
            Caption         =   "Contas a Pagar (Despesas)"
         End
         Begin VB.Menu Financeiro_Movimento01 
            Caption         =   "-"
         End
         Begin VB.Menu Financeiro_Transferencia 
            Caption         =   "Transferência entre Contas"
         End
         Begin VB.Menu Financeiro_Movimento02 
            Caption         =   "-"
         End
         Begin VB.Menu Financeiro_FluxoDeCaixa 
            Caption         =   "Fluxo de Caixa"
            Enabled         =   0   'False
         End
         Begin VB.Menu Financeiro_PosicaoFinanceira 
            Caption         =   "Posição Financeira"
            Enabled         =   0   'False
         End
      End
      Begin VB.Menu Financeiro_Linha02 
         Caption         =   "-"
      End
      Begin VB.Menu Financeiro_Cadastros 
         Caption         =   "Cadastros"
         Begin VB.Menu Financeiro_CadastroBancos 
            Caption         =   "Bancos"
         End
         Begin VB.Menu Financeiro_CadastroAgencia 
            Caption         =   "Agências Bancarias"
         End
      End
   End
   Begin VB.Menu Menu_Ferramentas 
      Caption         =   "Ferra&mentas"
      Begin VB.Menu Ferramentas_Calculadora 
         Caption         =   "Calculadora"
      End
      Begin VB.Menu Ferramentas_Linha01 
         Caption         =   "-"
      End
      Begin VB.Menu Fer_EnvioEmail 
         Caption         =   "Envio de email"
         Enabled         =   0   'False
      End
      Begin VB.Menu fer10 
         Caption         =   "-"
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
      End
      Begin VB.Menu Fer01 
         Caption         =   "-"
      End
      Begin VB.Menu Fer_CompactacaoBase 
         Caption         =   "Compactação da Base"
         Enabled         =   0   'False
      End
      Begin VB.Menu Fer02 
         Caption         =   "-"
      End
      Begin VB.Menu Fer_Backup 
         Caption         =   "Backup"
         Enabled         =   0   'False
      End
      Begin VB.Menu Fer_RestauracaoBackup 
         Caption         =   "Restauração do Banco de Dados"
         Enabled         =   0   'False
      End
      Begin VB.Menu Fer04 
         Caption         =   "-"
      End
      Begin VB.Menu Fer_Otimizacao 
         Caption         =   "Otimização da Base de Dados"
         Enabled         =   0   'False
      End
      Begin VB.Menu Fer05 
         Caption         =   "-"
      End
      Begin VB.Menu Fer_GruposUsuario 
         Caption         =   "Grupos e Usuário"
         Enabled         =   0   'False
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
   Begin VB.Menu Menu_TrocarEmpresa 
      Caption         =   "Trocar Empresa"
   End
   Begin VB.Menu Menu_Sobre 
      Caption         =   "S&obre"
   End
   Begin VB.Menu Menu_Ajuda 
      Caption         =   "&Ajuda"
      Enabled         =   0   'False
   End
   Begin VB.Menu Menu_Sair 
      Caption         =   "&Sair"
   End
End
Attribute VB_Name = "GestaoLocadora"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' O QUE PRECISA FAZER
'-Quando trazer o representante, trazer sempre o principal
'-Esta configurado a tecla F2 para chamar o cadastro relacionado ao campo
'-Refazer relatório de clientes separando os cliente ativos dos desativados
'-Todos os combos que tem o botões de cadastro (F2) deve atualizar-se para trazer a nova opção cadastrada
'-ativar a opção de tirar a foto dos relatórios
'-Colocar na configuração um flag para considera os valores compostos de valor e porcentagem, qual dos dois
'-Colocar uma opção que o cnpj ou campos chaves passem em branco.  Se tiver consisti.
'-Colocar na configuração uma opção para ativar e desativar as teclas de atalho.

Rem ***
' 20/10/06 - Rogério - Acertar para trazer as posições de registro corretamente, vazio, primeiro e último
Rem ***

'Option Explicit
Dim FSO As New FileSystemObject

Dim PathLicenca As String
Dim lFoundDataBase As Boolean

Private Sub SToExit()
          Unload Me
End Sub

Private Sub Cad_Agencia_Click()
          CadastroAgencias.Show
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

Private Sub Cadastro_TabelaBloqueios_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Bloqueios"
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

Private Sub Cadastro_Clientes_Click()
        CadastroClientes.Show
End Sub

Private Sub Cadastro_Fornecedor_Click()
        CadastroFornecedor.Show
End Sub

Private Sub Estoque_CadastroFornecedor_Click()
        FinanceiroFornecedor.Show
End Sub

Private Sub Estoque_CadastroLocalEstoque_Click()
        VendasProdutoLocalEstoque.Show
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

Private Sub Ferramentas_Email_Click()
        ToolsConfigurationsEmail.Show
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
           FinanceiroControleCheque.Show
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

Private Sub Financeiro_Receitas_Click()
        FinanceiroContasAReceber.Show
End Sub

Private Sub Financeiro_TabelaTipoDeDocumento_Click()
        TabelaTipoDeDocumento.Show
End Sub

Private Sub mctabworkbook1_Click()

End Sub

Private Sub MDIForm_Activate()
        'logomarca
        If Dir$(IniPathMainLogo) <> vbNullString Then
           picOriginal.Picture = LoadPicture(IniPathMainLogo)
           MDIForm_Resize
        Else
           picOriginal.Picture = LoadPicture()
        End If
        
End Sub

Private Sub MDIForm_Click()
VideoLocadora.Show
End Sub

Private Sub MDIForm_Initialize()
        'ToolsPasswords.Show
        IniColorGoFocus = vbYellow
        IniColorLostFocus = vbWhite
End Sub

Private Sub MDIForm_Load()
        Dim VerNum As String
        Dim HDSerialNumber As String

        Screen.MousePointer = vbHourglass
        Show
        
        With mcroundbuttonMenuPrincipal
             .Top = 120
             .Left = 120
             .BackColor = RGB(193, 223, 269)
        End With
        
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
                  If Dir$(App.Path & "\GestaoLocadora.ini") = vbNullString Then
                     S_CreateIni
                  Else
                     S_LoadINI

                    If IniToShowApresentation Then SplashApresentacao.ShowSplash
                    GestaoLocadora.Enabled = True

                    Rem *** informações atualizadas no barra da tela principal
                    S_Message "Comprimentos do sistema para o usuário..."
                              S_Compliments
                              
                    S_Message "Estabelecendo a Versão do sistema..."
                              VerNum = CStr(App.Major) & "." & CStr(App.Minor) & "." & CStr(App.Revision)
                              GestaoLocadora.Caption = "Gestão Empresarial -  07/2006 - Versão " & VerNum

                     Rem *** verifica base de dados
                     Let lFoundDataBase = True
                     S_Message "Verifica a existencia da base dados"
                                Do While lFoundDataBase
                                            Let lFoundDataBase = False
                                            If Not F_IsFileExist(IniPathDataBase) Then
                                               If MsgBox("A Base de Dados não foi localizado no caminho atual. " & vbCrLf & "Deseja procurar rota alternativa ? ", _
                                                         vbInformation + vbYesNo, _
                                                         "Base de Dados e, rota Alternativa...") = vbYes Then

                                                  lFoundDataBase = F_LocationDatabase(FSO.GetFolder(App.Path), "Locadora.mdb")
                                                  If Not lFoundDataBase Then
                                                     If MsgBox("Não foi localizado a base no módulo automatico, deseja informar manualmente?", _
                                                               vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                                               "Pedido de operação manual!") = vbYes Then
                                                               
                                                               Dim FlagFeito As Boolean
                                                               Do While True
                                                                        IniPathDataBase = InputBox("Informe o caminho onde localiza-se o banco de dados, assim como o nome da base. ex.:C:\windows\Locadora.mdb", _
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
                                                                  S_WriteINI App.Path & "\GestaoLocadora.ini", "Path", "DataBase", IniPathDataBase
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
        
        'on error GoTo err_MDIForm

        If MsgBox("Deseja Realmente sair...?", vbInformation + vbYesNo, "Sair do Sistema...") = vbYes Then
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

        picStretched.Move 0, 0, ScaleWidth, ScaleHeight

        'picStretched.PaintPicture picOriginal, (picStretched.Width / 2) - (picOriginal.Width / 2), (picStretched.Height / 2) - (picOriginal.Height / 2), picOriginal.ScaleWidth, picOriginal.ScaleHeight
        picStretched.PaintPicture picOriginal, 0, 0, picOriginal.ScaleWidth, picOriginal.ScaleHeight
        Picture = picStretched.Image

End Sub

Private Sub Menu_Empresas_Click()
          Empresas.Show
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

Private Sub StatusBarMDI_PanelDblClick(ByVal Panel As MSComctlLib.Panel)
        Select Case Panel.Index
               Case 3
                    Empresas.txtAutomatico.Text = EmpresaID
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

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keySair": SToExit
               Case "keyClientes": CadastroClientes.Show
               Case "keyProdutos"
                    With VendasProdutos
                         .PassVarWhoTable = "Produtos"
                        .Show
                    End With
               Case "keyOrcamento": VendasOrcamentos.Show
               'Case "keyReceber": Let FlagCPR = True: FinanceiroContas.Show
               'Case "keyPagar": Let FlagCPR = False: FinanceiroContas.Show
'               Case "keyOrcamentoVenda": EventoOrcamentoVenda.Show
        End Select
End Sub

Private Sub Vendas_CadastroClientes_Click()
        VendasClientes.Show
End Sub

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

Private Sub Vendas_Requisicao_Click()
        VendasRequisicao.Show
End Sub

Private Sub Vendas_TabelaCondicoesPagamento_Click()
        With TabelasGenericas
             .PassVarWhoTable = "Condicoes de Pagamento"
             .PassVarWhoSex = True
             .Show
        End With
End Sub
