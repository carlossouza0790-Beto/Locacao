VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ToolsSensitiveSearchCadastros 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pesquisa "
   ClientHeight    =   8400
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   15690
   Icon            =   "ToolsSensitiveSearchClientes.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8400
   ScaleWidth      =   15690
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameConsulta 
      Height          =   8415
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   15615
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridConsultas 
         Height          =   6255
         Left            =   2400
         TabIndex        =   5
         Top             =   2040
         Width           =   12975
         _ExtentX        =   22886
         _ExtentY        =   11033
         _Version        =   393216
         ForeColorFixed  =   8388608
         Appearance      =   0
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Frame Frame8 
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
         Height          =   1815
         Left            =   2400
         TabIndex        =   1
         Top             =   120
         Width           =   12975
         Begin VB.Frame Frame1 
            Caption         =   "Pesquisar por:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   1575
            Left            =   120
            TabIndex        =   8
            Top             =   240
            Width           =   2895
            Begin VB.OptionButton OptPesquisa 
               Caption         =   "Objeto"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00404040&
               Height          =   255
               Index           =   4
               Left            =   600
               TabIndex        =   13
               Top             =   1200
               Visible         =   0   'False
               Width           =   2175
            End
            Begin VB.OptionButton OptPesquisa 
               Caption         =   "Fatura"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00404040&
               Height          =   255
               Index           =   3
               Left            =   600
               TabIndex        =   12
               Top             =   960
               Visible         =   0   'False
               Width           =   2175
            End
            Begin VB.OptionButton OptPesquisa 
               Caption         =   "Nome"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00404040&
               Height          =   255
               Index           =   2
               Left            =   600
               TabIndex        =   11
               Top             =   720
               Width           =   2175
            End
            Begin VB.OptionButton OptPesquisa 
               Caption         =   "Apelido"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00404040&
               Height          =   255
               Index           =   1
               Left            =   600
               TabIndex        =   10
               Top             =   480
               Value           =   -1  'True
               Width           =   2175
            End
            Begin VB.OptionButton OptPesquisa 
               Caption         =   "CNPJ"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00404040&
               Height          =   255
               Index           =   0
               Left            =   600
               TabIndex        =   9
               Top             =   240
               Width           =   2175
            End
         End
         Begin VB.TextBox txtDescricao 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   3120
            MaxLength       =   100
            TabIndex        =   7
            ToolTipText     =   "Informe o que procura..."
            Top             =   480
            Width           =   6855
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   1
            Left            =   11040
            TabIndex        =   2
            ToolTipText     =   "Pesquisar "
            Top             =   240
            Width           =   1815
            _ExtentX        =   3201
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
            Picture         =   "ToolsSensitiveSearchClientes.frx":0C9A
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   2
            Left            =   11040
            TabIndex        =   3
            ToolTipText     =   "Retirar Filtro"
            Top             =   960
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   1085
            Caption         =   "Retirar Filtro"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "ToolsSensitiveSearchClientes.frx":0EA3
            BackColor       =   14215660
         End
         Begin VB.Label Label3 
            Caption         =   "Pesquisar"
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
            Height          =   255
            Left            =   3120
            TabIndex        =   4
            Top             =   240
            Width           =   1335
         End
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   0
         Left            =   120
         TabIndex        =   6
         ToolTipText     =   "Sair da consulta"
         Top             =   7200
         Width           =   1815
         _ExtentX        =   3201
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
         Picture         =   "ToolsSensitiveSearchClientes.frx":108C
         BackColor       =   14215660
      End
      Begin VB.Image Image2 
         Height          =   1815
         Left            =   120
         Picture         =   "ToolsSensitiveSearchClientes.frx":127E
         Top             =   360
         Width           =   1815
      End
   End
End
Attribute VB_Name = "ToolsSensitiveSearchCadastros"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim FlagPesquisar As Boolean
Dim Wy As Integer
Dim Consulta As String
Dim Parametro As String
Dim rstPesquisarEventos As New ADODB.Recordset
Dim cmdPesquisarEventos As New ADODB.Command
Private myWhoParameters As Variant
Private myWhoForm As Variant
Private myWhoField As Variant
Private myWhoRelationShip As Variant
Private myWhoSql As Variant

Public Property Let PassVarWhoParameters(ByVal vNewValue As Variant)
         myWhoParameters = vNewValue
End Property

Public Property Let PassVarWhoForm(ByVal vNewValue As Variant)
         myWhoForm = vNewValue
End Property

Public Property Let PassVarWhoField(ByVal vNewValue As Variant)
         myWhoField = vNewValue
End Property

Public Property Let PassVarWhoRelationShip(ByVal vNewValue As Variant)
         myWhoRelationShip = vNewValue
End Property

Public Property Let PassVarWhoSql(ByVal vNewValue As Variant)
         myWhoSql = vNewValue
End Property

Private Sub SortByColumn(ByVal sort_column As Integer)
   
    MSHFlexGridConsultas.Visible = False
    MSHFlexGridConsultas.Refresh

    ' Classifica usando a coluna clicada.
    MSHFlexGridConsultas.Col = sort_column
    MSHFlexGridConsultas.ColSel = sort_column
    MSHFlexGridConsultas.Row = 0
    MSHFlexGridConsultas.RowSel = 0

    ' Se esta for uma nova coluna de classificação, classifique em ordem crescente.
    ' Caso contrário, altere a ordem de classificação que usamos.
    If m_SortColumn <> sort_column Then
        m_SortOrder = flexSortGenericAscending
    ElseIf m_SortOrder = flexSortGenericAscending Then
        m_SortOrder = flexSortGenericDescending
    Else
     m_SortOrder = flexSortGenericAscending
    End If
    MSHFlexGridConsultas.Sort = m_SortOrder

    ' Restaura o nome da coluna de classificação anterior.
    If m_SortColumn >= 0 Then
        MSHFlexGridConsultas.TextMatrix(0, m_SortColumn) = _
            Mid$(MSHFlexGridConsultas.TextMatrix(0, m_SortColumn), 3)
    End If

    ' Exibe o nome da nova coluna de classificação.
    m_SortColumn = sort_column
    If m_SortOrder = flexSortGenericAscending Then
        MSHFlexGridConsultas.TextMatrix(0, m_SortColumn) = "> " & _
            MSHFlexGridConsultas.TextMatrix(0, m_SortColumn)
    Else
        MSHFlexGridConsultas.TextMatrix(0, m_SortColumn) = "< " & _
            MSHFlexGridConsultas.TextMatrix(0, m_SortColumn)
    End If
    ' Exibe o FlexGrid.
    MSHFlexGridConsultas.Visible = True
End Sub
Private Sub FiltrarLctos()
        
        On Error GoTo ErrFiltrar
        If Len(txtDescricao.Text) > 2 Or (Len(txtDescricao.Text) > 0 And FlagPesquisar) Then
                FlagPesquisar = False
                If OptPesquisa(0).Value Then
                     Select Case myWhoForm
                           Case "CadastroBancos"
                                 Consulta = "SP_ReturnConsultaBancoPorNumero"
                           Case "CadastroClientes"
                                 Consulta = "SP_ReturnConsultaClientePorCodigo"
                           Case "Cadastro_Fornecedor"
                                 Consulta = "SP_ReturnConsultaFornecedoresPorNome"
                           Case "Cadastro_Mecanico"
                                 Consulta = "SP_ReturnConsultaMecanicosPorNome"
                           Case "Cadastro_Servicos"
                                Consulta = "SP_ReturnConsultaServicosPorCodigo"
                           Case "CadastroPecas"
                                 Consulta = "SP_ReturnConsultaPecasPorCodigo"
                           Case "TabelaNaturezaOperacao"
                                 Consulta = "SP_ReturnConsultaCFOPPorCodigo"
                                 
                           Case "Vendas_CadastroFuros"
                                 Consulta = "SP_ReturnConsultaFurosPorCodigo"
                           Case "VendasAcessoriosProdutos"
                                  Consulta = "SP_ReturnConsultaAcessoriosPorCodigo"
                           Case "VendasProdutos"
                                  Consulta = IIf(myWhoField = "Equipamentos", "SP_ReturnConsultaEquipamentosPorCodigo", "SP_ReturnConsultaAcessoriosPorCodigo")
                            Case "CadastroClientes"
                                  Consulta = "SP_ReturnConsultaClientePorCNPJ"
                            Case "VendasObra"
                                  Consulta = "SP_ReturnConsultaObrasPorCliente"
                            Case "VendasRepresentante"
                                  Consulta = "SP_ReturnConsultaRepresentantePorNome"
                            Case "VendasTransportadora"
                                  Consulta = "SP_ReturnConsultaTransportadoraPorNome"
                            Case "ConsultaFaturasEmitidas"
                                 If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorApelido"
                             Case "EventosAjusteEstoque"
                                  If myWhoField = "Produtos" Then Consulta = "SP_ReturnConsultaPecasPorCodigo"
                                  If myWhoField = "Ajuste" Then Consulta = "SP_ReturnConsultaAjustePorData"
                            Case "Orcamento_Manutencao"
                                 If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorApelido"
                                 If myWhoField = "Obra" Then Consulta = "SP_ReturnConsultaObrasPorCliente"
                            Case "VendasOrcamentos"
                                  If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorCodigo"
                                  If myWhoField = "Equipamentos" Then Consulta = "SP_ReturnConsultaEquipamentosPorCodigo"
                                  If myWhoField = "Acessorios" Then Consulta = "SP_ReturnConsultaAcessoriosPorCodigo"
                            Case "VendasOrcamentosRenovacao"
                                   Consulta = "SP_ReturnConsultaOrcamentosPorCliente"
                            Case "VendasDevolucaoParcialEquipamentos"
                                 If myWhoField = "Patrimonio" Then
                                        Consulta = "SP_ReturnConsultaContratoPorPatrimonio"
                                 Else
                                        Consulta = "SP_ReturnConsultaDevolucaoPorCodigo"
                                 End If
                            Case "VendasSubstituicaoEquipamentos"
                                 If myWhoField = "Patrimonio" Then
                                        Consulta = "SP_ReturnConsultaContratoPorPatrimonio"
                                 Else
                                       Consulta = "SP_ReturnConsultaSubstituicaoPorCodigo"
                                 End If
                            Case "ManutencaoOSInterna"
                                 If myWhoField = "OrdemServiço" Then Consulta = "SP_ReturnConsultaOSInternaPorStatus"
                                 If myWhoField = "Equipamento" Then Consulta = "SP_ReturnConsultaEquipamentosPorDescricao"
                                 If myWhoField = "Servicos" Then Consulta = "SP_ReturnConsultaServicosPorCodigo"
                                 If myWhoField = "Pecas" Then Consulta = "SP_ReturnConsultaPecasPorCodigo"
                            Case "ManutencaoOSTerceiros"
                                 If myWhoField = "OrdemServiço" Then Consulta = "SP_ReturnConsultaOSTerceiroPorStatus"
                                 If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorNome"
                                 If myWhoField = "Equipamento" Then Consulta = "SP_ReturnConsultaEquipamentosPorDescricao"
                                 If myWhoField = "Servicos" Then Consulta = "SP_ReturnConsultaServicosPorCodigo"
                                 If myWhoField = "Pecas" Then Consulta = "SP_ReturnConsultaPecasPorCodigo"
                            Case "ManutencaoPedidosCompra"
                                 If myWhoField = "PedidoCompras" Then Consulta = "SP_ReturnConsultaPedidoCompraPorCodigo"
                                 If myWhoField = "Fornecedor" Then Consulta = "SP_ReturnConsultaFornecedoresPorApelido"
                                 If myWhoField = "Pecas" Then Consulta = "SP_ReturnConsultaPecasPorCodigo"
                            Case "Orcamento_EquipamentosCompleto"
                                If myWhoField = "ID" Then Consulta = "SP_ReturnConsultaOrcamentoCompletoPorData"
                            Case "Orcamento_Equipamentos"
                                 Consulta = IIf(myWhoField = "Cliente", "SP_ReturnConsultaClientePorCodigo", "SP_ReturnConsultaObrasPorCliente")
                                 If myWhoField = "Equipamentos" Then Consulta = "SP_ReturnConsultaEquipamentosPorCodigo"
                            Case "VendasOrcamentosFuros"
                                   Consulta = IIf(myWhoField = "Furos", "SP_ReturnConsultaFurosPorCodigo", "SP_ReturnConsultaOrcamentoFuroPorFatura")
                                   If myWhoField = "Furos" Then Consulta = "SP_ReturnConsultaFurosPorCodigo"
                                   If myWhoField = "OrcamentosFuros" Then Consulta = "SP_ReturnConsultaOrcamentoFuroPorFatura"
                                   If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientesPorCNPJ"
                                   If myWhoField = "Obra" Then Consulta = "SP_ReturnConsultaObrasPorCliente"
                            Case "EventosBoletos"
                                  Consulta = "SP_ReturnConsultaClientePorCNPJ"
                            Case "EventosOrdemServico"
                                 Consulta = "SP_ReturnConsultaClientePorCNPJ"
                            Case "EventosOrdemServicoPropria"
                                  If myWhoField = "Produtos" Then Consulta = "SP_ReturnConsultaEquipamentosPorCodigo"
                            Case "FaturamentoNfe"
                                  If myWhoField = "Clientes" Then Consulta = "SP_ReturnConsultaClientesPorNome"
                                  If myWhoField = "Produtos" Then Consulta = "SP_ReturnConsultaEquipamentosPorCodigo"
                                  If myWhoField = "Acessorios" Then Consulta = "SP_ReturnConsultaAcessoriosPorCodigo"
                            Case "EventosRecibos"
                                 Consulta = "SP_ReturnConsultaClientePorCodigo"
                            Case "FinanceiroControleChequesRecebidos"
                                  Consulta = "SP_ReturnConsultaChequesRecebidosPorData"
                            Case "FinanceiroFinanceiro"
                                  If myWhoField = "ID" Then Consulta = IIf(myWhoSql = "SP_Return_FinanceiroReceitas", "SP_ReturnConsultaReceitasPorDocumento", "SP_ReturnConsultaDespesasPorDocumento")
                                  If myWhoField = "Clientes" Then Consulta = "SP_ReturnConsultaClientesPorCNPJ"
                                  If myWhoField = "Fornecedores" Then Consulta = "SP_ReturnConsultaFornecedoresPorNome"
                     End Select
                End If
                'Apelido
                If OptPesquisa(1).Value Then
                     Select Case myWhoForm
                           Case "CadastroBancos"
                                 Consulta = "SP_ReturnConsultaBancoPorNome"
                           Case "CadastroClientes"
                                  Consulta = "SP_ReturnConsultaClientePorApelido"
                           Case "Cadastro_Fornecedor"
                                 Consulta = "SP_ReturnConsultaFornecedoresPorApelido"
                           Case "Cadastro_Mecanico"
                                 Consulta = "SP_ReturnConsultaMecanicosPorApelido"
                           Case "Vendas_CadastroFuros"
                                 Consulta = "SP_ReturnConsultaFurosPorDescricao"
                           Case "VendasAcessoriosProdutos"
                                  Consulta = "SP_ReturnConsultaAcessoriosPorDescricao"
                           Case "Cadastro_Servicos"
                                Consulta = "SP_ReturnConsultaServicosPorDescricao"
                           Case "CadastroPecas"
                                 Consulta = "SP_ReturnConsultaPecasPorDescricao"
                           Case "VendasProdutos"
                                 Consulta = IIf(myWhoField = "Equipamentos", "SP_ReturnConsultaEquipamentosPorDescricao", "SP_ReturnConsultaAcessoriosPorDescricao")
                            Case "VendasObra"
                                  Consulta = "SP_ReturnConsultaObrasPorNome"
                            Case "VendasRepresentante"
                                  Consulta = "SP_ReturnConsultaRepresentantePorApelido"
                            Case "VendasTransportadora"
                                  Consulta = "SP_ReturnConsultaTransportadoraPorApelido"
                            Case "TabelaNaturezaOperacao"
                                 Consulta = "SP_ReturnConsultaCFOPPorDescricao"
                            Case "EventosAjusteEstoque"
                                  If myWhoField = "Produtos" Then Consulta = "SP_ReturnConsultaPecasPorDescricao"
                                  If myWhoField = "Ajuste" Then Consulta = "SP_ReturnConsultaAjustePorPeca"
                            Case "ConsultaFaturasEmitidas"
                                 If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorApelido"
                            Case "Orcamento_Manutencao"
                                 If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorApelido"
                                 If myWhoField = "Obra" Then Consulta = "SP_ReturnConsultaObrasPorNome"
                            Case "VendasOrcamentos"
                                  If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorApelido"
                                  If myWhoField = "Equipamentos" Then Consulta = "SP_ReturnConsultaEquipamentosPorDescricao"
                                  If myWhoField = "Acessorios" Then Consulta = "SP_ReturnConsultaAcessoriosPorDescricao"
                            Case "ManutencaoOSInterna"
                                 If myWhoField = "OrdemServiço" Then Consulta = "SP_ReturnConsultaOSInternaPorEquipamento"
                                 If myWhoField = "Equipamento" Then Consulta = "SP_ReturnConsultaEquipamentosPorDescricao"
                                 If myWhoField = "Servicos" Then Consulta = "SP_ReturnConsultaServicosPorDescricao"
                                 If myWhoField = "Pecas" Then Consulta = "SP_ReturnConsultaPecasPorDescricao"
                            Case "ManutencaoOSTerceiros"
                                 If myWhoField = "OrdemServiço" Then Consulta = "SP_ReturnConsultaOSTerceiroPorCliente"
                                 If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorApelido"
                                 If myWhoField = "Equipamento" Then Consulta = "SP_ReturnConsultaEquipamentosPorDescricao"
                                 If myWhoField = "Servicos" Then Consulta = "SP_ReturnConsultaServicosPorDescricao"
                                 If myWhoField = "Pecas" Then Consulta = "SP_ReturnConsultaPecasPorDescricao"
                            Case "ManutencaoPedidosCompra"
                                 If myWhoField = "PedidoCompras" Then Consulta = "SP_ReturnConsultaPedidoCompraPorFornecedor"
                                 If myWhoField = "Fornecedor" Then Consulta = "SP_ReturnConsultaFornecedoresPorNome"
                                 If myWhoField = "Pecas" Then Consulta = "SP_ReturnConsultaPecasPorDescricao"
                            Case "Orcamento_Equipamentos"
                                 Consulta = IIf(myWhoField = "Cliente", "SP_ReturnConsultaClientePorApelido", "SP_ReturnConsultaObrasPorApelido")
                                 If myWhoField = "Equipamentos" Then Consulta = "SP_ReturnConsultaEquipamentosPorDescricao"
                            Case "Orcamento_EquipamentosCompleto"
                                 Consulta = IIf(myWhoField = "Cliente", "SP_ReturnConsultaClientePorApelido", "SP_ReturnConsultaObrasPorApelido")
                                 If myWhoField = "ID" Then Consulta = "SP_ReturnConsultaOrcamentoCompletoPorCliente"
                                 If myWhoField = "Equipamentos" Then Consulta = "SP_ReturnConsultaEquipamentosPorDescricao"
                                 
                            Case "VendasOrcamentosFuros"
                                   Consulta = IIf(myWhoField = "Furos", "SP_ReturnConsultaFurosPorDescricao", "SP_ReturnConsultaOrcamentoFuroPorCliente")
                                   If myWhoField = "Furos" Then Consulta = "SP_ReturnConsultaFurosPorDescricao"
                                   If myWhoField = "OrcamentosFuros" Then Consulta = "SP_ReturnConsultaOrcamentoFuroPorCliente"
                                   If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorApelido"
                                   If myWhoField = "Obra" Then Consulta = "SP_ReturnConsultaObrasPorApelido"
                           Case "VendasDevolucaoParcialEquipamentos"
                                   If myWhoField = "Patrimonio" Then
                                        Consulta = "SP_ReturnConsultaContratoPorPatrimonio"
                                   Else
                                        Consulta = "SP_ReturnConsultaDevolucaoPorContrato"
                                   End If
                           Case "VendasSubstituicaoEquipamentos"
                                    If myWhoField = "Patrimonio" Then
                                        Consulta = "SP_ReturnConsultaContratoPorPatrimonio"
                                    Else
                                         Consulta = "SP_ReturnConsultaSubstituicaoPorContrato"
                                    End If
                           Case "EventosRecibos"
                                 Consulta = "SP_ReturnConsultaClientePorApelido"
                           Case "EventosBoletos"
                                  Consulta = "SP_ReturnConsultaClientePorApelido"
                           Case "EventosOrdemServico"
                                 Consulta = "SP_ReturnConsultaClientePorApelido"
                           Case "EventosOrdemServicoPropria"
                                  If myWhoField = "Produtos" Then Consulta = "SP_ReturnConsultaEquipamentosPorDescricao"
                           Case "FaturamentoNfe"
                                  If myWhoField = "Clientes" Then Consulta = "SP_ReturnConsultaClientePorApelido"
                                  If myWhoField = "Produtos" Then Consulta = "SP_ReturnConsultaEquipamentosPorDescricao"
                                  If myWhoField = "Acessorios" Then Consulta = "SP_ReturnConsultaAcessoriosPorDescricao"
                            Case "FinanceiroControleChequesRecebidos"
                                  Consulta = "SP_ReturnConsultaChequesRecebidosPorCliente"
                            Case "FinanceiroFinanceiro"
                                  If myWhoField = "ID" Then Consulta = IIf(myWhoSql = "SP_Return_FinanceiroReceitas", "SP_ReturnConsultaReceitasPorNome", "SP_ReturnConsultaDespesasPorNome")
                                  If myWhoField = "Clientes" Then Consulta = "SP_ReturnConsultaClientePorApelido"
                                  If myWhoField = "Fornecedores" Then Consulta = "SP_ReturnConsultaFornecedoresPorApelido"
                     End Select
                End If
                'Nome
                If OptPesquisa(2).Value Then
                     Select Case myWhoForm
                            Case "ConsultaFaturasEmitidas"
                                 If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorNome"
                            Case "CadastroClientes"
                                  Consulta = "SP_ReturnConsultaClientePorNome"
                            Case "VendasProdutos"
                                  Consulta = IIf(myWhoField = "Equipamentos", "SP_ReturnConsultaEquipamentosPorPatrimonio", "SP_ReturnConsultaAcessoriosPorCodigo")
                            Case "VendasObra"
                                  Consulta = "SP_ReturnConsultaObrasPorEndereco"
                            Case "Orcamento_Manutencao"
                                 If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorNome"
                             Case "ManutencaoOSInterna"
                                 If myWhoField = "OrdemServiço" Then Consulta = "SP_ReturnConsultaOSInternaPorPatrimonio"
                                 If myWhoField = "Equipamento" Then Consulta = "SP_ReturnConsultaEquipamentosPorPatrimonio"
                            Case "ManutencaoOSTerceiros"
                                 If myWhoField = "OrdemServiço" Then Consulta = "SP_ReturnConsultaOSTerceiroPorEquipamento"
                                 If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorNome"
                                 If myWhoField = "Equipamento" Then Consulta = "SP_ReturnConsultaOSPorEquipamento"
                             Case "ManutencaoPedidosCompra"
                                 If myWhoField = "PedidoCompras" Then Consulta = "SP_ReturnConsultaPedidoCompraPorStatus"
                            Case "Orcamento_Equipamentos"
                                 Consulta = IIf(myWhoField = "Cliente", "SP_ReturnConsultaClientePorNome", "SP_ReturnConsultaObrasPorNome")
                                 If myWhoField = "Equipamentos" Then Consulta = "SP_ReturnConsultaEquipamentosPorDescricao"
                            Case "Orcamento_EquipamentosCompleto"
                                 Consulta = IIf(myWhoField = "Cliente", "SP_ReturnConsultaClientePorNome", "SP_ReturnConsultaObrasPorNome")
                                 If myWhoField = "ID" Then Consulta = "SP_ReturnConsultaOrcamentoCompletoPorObra"
                                 If myWhoField = "Equipamentos" Then Consulta = "SP_ReturnConsultaEquipamentosPorDescricao"
                                 
                            Case "VendasOrcamentosFuros"
                                   If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorNome"
                            Case "VendasDevolucaoParcialEquipamentos"
                                 Consulta = "SP_ReturnConsultaDevolucaPorCliente"
                            Case "VendasOrcamentos"
                                  If myWhoField = "Cliente" Then Consulta = "SP_ReturnConsultaClientePorNome"
                                  If myWhoField = "Equipamentos" Then Consulta = "SP_ReturnConsultaEquipamentosPorPatrimonio"
                            Case "VendasSubstituicaoEquipamentos"
                                 Consulta = "SP_ReturnConsultaSubstituicaoPorCliente"
                            Case "EventosRecibos"
                                 Consulta = "SP_ReturnConsultaClientePorNome"
                            Case "EventosOrdemServicoPropria"
                                  If myWhoField = "Produtos" Then Consulta = "SP_ReturnConsultaEquipamentosPorPatrimonio"
                            Case "FaturamentoNfe"
                                  If myWhoField = "Clientes" Then Consulta = "SP_ReturnConsultaClientePorNome"
                                  If myWhoField = "Produtos" Then Consulta = "SP_ReturnConsultaEquipamentosPorPatrimonio"
                           Case "FinanceiroControleChequesRecebidos"
                                  Consulta = "SP_ReturnConsultaChequesRecebidosPorCheque"
                            Case "FinanceiroFinanceiro"
                                  If myWhoField = "ID" Then Consulta = IIf(myWhoSql = "SP_Return_FinanceiroReceitas", "SP_ReturnConsultaReceitasPorVencimento", "SP_ReturnConsultaDespesasPorVencimento")
                                  If myWhoField = "Clientes" Then Consulta = "SP_ReturnConsultaClientePorNome"
                                  
                     End Select
                End If
                If OptPesquisa(3).Value Then
                     Select Case myWhoForm
                        Case "FinanceiroFinanceiro"
                             Consulta = IIf(myWhoSql = "SP_Return_FinanceiroReceitas", "SP_ReturnConsultaReceitasPorNota", "SP_ReturnConsultaDespesasPorNota")
                    End Select
                End If
                If OptPesquisa(4).Value Then
                     STitle
                     Select Case myWhoForm
                        Case "FinanceiroFinanceiro"
                             Consulta = IIf(myWhoSql = "SP_Return_FinanceiroReceitas", "SP_ReturnConsultaReceitasPorObjeto", "SP_ReturnConsultaDespesasPorObjeto")
                    End Select
                End If
                
                If (OptPesquisa(0).Caption = "Data" And OptPesquisa(0).Value) Or (OptPesquisa(2).Caption = "Vencimento" And OptPesquisa(2).Value) Then
                        Parametro = txtDescricao.Text
                Else
                       If myWhoForm = "VendasSubstituicaoEquipamentos" And myWhoField = "Patrimonio" Then
                           Parametro = txtDescricao.Text
                       Else
                           Parametro = "%" & txtDescricao.Text & "%"
                       End If
                End If
                If Parametro = "" Then
                   MsgBox "Nenhum parametro definido. Escolha um campo para efetuar a pesquisa", vbExclamation, "Consistencia de Pesquisa"
                   Exit Sub
                End If
                Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                    cmdPesquisarEventos.CommandText = Consulta
                Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Parametro, adCmdStoredProc)
                With rstPesquisarEventos
                     STitle
                     If .RecordCount > 0 Then
                        Do While Not .EOF
                                Select Case myWhoForm
                                       Case "CadastroBancos"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Bancos
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!numero), vbNullString, !numero)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Agencia), vbNullString, !Agencia)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!ContaCorrente), vbNullString, !ContaCorrente)
                                       Case "CadastroClientes"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Cliente
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                                       
                                       Case "Cadastro_Fornecedor"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Fornecedor
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                       Case "Cadastro_Mecanico"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Mecanico
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Apelido), vbNullString, !Apelido)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Telefone), vbNullString, !Telefone)
                                       Case "Cadastro_Servicos"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Servico
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                       Case "CadastroPecas"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Peça
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Localizacao), vbNullString, !Localizacao)
                                       Case "EventosAjusteEstoque"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Peça
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Localizacao), vbNullString, !Localizacao)
                                       
                                       Case "Vendas_CadastroFuros"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Furo
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Preco), 0, Format(!Preco, cMaskCurrency))
                                       Case "ConsultaFaturasEmitidas"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Cliente
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                                       
                                       Case "EventosEntradaEstoque"
                                                If myWhoField = "EntradaEstoque" Then
                                                
                                                Else
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Peça
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                                End If
                                       Case "EventosBoletos"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Cliente
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                                       Case "EventosOrdemServico"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_OrdemServico
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Equipamento), vbNullString, !Equipamento)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Cliente), vbNullString, !Codigo)
                                       Case "TabelaNaturezaOperacao"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_CFOP
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!CFOP), vbNullString, !CFOP)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                       Case "VendasAcessoriosProdutos"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Componente
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                       Case "VendasProdutos"
                                                If myWhoField = "Equipamentos" Then
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Produto
                                                Else
                                                     MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Componente
                                                End If
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                                If OptPesquisa(2).Value Then MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                                                If OptPesquisa(2).Value Then MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                       Case "VendasObra"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Obras
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                                        Case "VendasTransportadora"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Transportadora
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                        Case "VendasRepresentante"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Representante
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Apelido), vbNullString, !Apelido)
                                        Case "VendasOrcamentos"
                                                 If myWhoField = "Cliente" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Cliente
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)

                                                 Else
                                                        If myWhoField = "Equipamentos" Then
                                                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Produto
                                                        Else
                                                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Componente
                                                        End If
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                                        If OptPesquisa(2).Value Then
                                                             MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                                                        End If
                                                 End If
                                        Case "VendasOrcamentosRenovacao"
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Orcamento
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = F_Zero(!ID_Orcamento, 5)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Fatura), vbNullString, !Fatura)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                                        Case "Orcamento_Manutencao"
                                                  If myWhoField = "Cliente" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Cliente
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = IIf(IsNull(!Contato), vbNullString, !Contato)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 8) = IIf(IsNull(!Telefone), vbNullString, !Telefone)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 9) = IIf(IsNull(!email), vbNullString, !email)
                                                   End If
                                                   If myWhoField = "Obra" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Obras
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                   End If
                                        Case "VendasDevolucaoParcialEquipamentos"
                                                   If myWhoField = "Patrimonio" Then
                                                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Orcamento
                                                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = F_Zero(!ID_Orcamento, 5)
                                                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                                   Else
                                                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_DevolucaoParcial
                                                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = F_Zero(!ID_DevolucaoParcial, 5)
                                                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                                  End If
                                        Case "VendasSubstituicaoEquipamentos"
                                                If myWhoField = "Patrimonio" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Orcamento
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = F_Zero(!ID_Orcamento, 5)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataInicioContrato), vbNullString, !DataInicioContrato)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                                                        
                                                Else
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Substituicao
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = F_Zero(!ID_Substituicao, 5)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(!status, "EFETIVADA", "NÃO EFETIVADA")
                                                End If
                                        Case "ManutencaoOSInterna"
                                              If myWhoField = "OrdemServiço" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_OrdemServico
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = F_Zero(!ID_OrdemServico, 5)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataEmissao), vbNullString, !DataEmissao)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Equipamento), vbNullString, !Equipamento)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!status), vbNullString, !status)
                                               End If
                                              
                                               If myWhoField = "Equipamento" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Produto
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                               End If
                                               If myWhoField = "Servicos" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Servico
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Valor), vbNullString, Format(!Valor, cMaskCurrency))
                                               End If
                                               If myWhoField = "Pecas" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Peça
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!EstoqueAtual), vbNullString, !EstoqueAtual)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!PrecoVenda), vbNullString, Format(!PrecoVenda, cMaskCurrency))
                                               End If
                                        Case "ManutencaoOSTerceiros"
                                               If myWhoField = "OrdemServiço" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_OrdemServico
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = F_Zero(!ID_OrdemServico, 5)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataEmissao), vbNullString, !DataEmissao)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Equipamento), vbNullString, !Equipamento)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!status), vbNullString, !status)
                                               End If
                                               If myWhoField = "Cliente" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Cliente
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                                               End If
                                               If myWhoField = "Equipamento" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Produto
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                               
                                               End If
                                               If myWhoField = "Servicos" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Servico
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Valor), vbNullString, Format(!Valor, cMaskCurrency))
                                               End If
                                               If myWhoField = "Pecas" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Peça
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!EstoqueAtual), vbNullString, !EstoqueAtual)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!PrecoVenda), vbNullString, Format(!PrecoVenda, cMaskCurrency))
                                               End If
                                        Case "ManutencaoPedidosCompra"
                                             If myWhoField = "PedidoCompras" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_PedidoCompra
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = F_Zero(!ID_PedidoCompra, 5)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataEmissao), vbNullString, !DataEmissao)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Fornecedor), vbNullString, !Fornecedor)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!AprovadoPor), vbNullString, !AprovadoPor)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!TotalPedido), vbNullString, Format(!TotalPedido, cMaskCurrency))
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!status), vbNullString, !status)
                                               
                                               End If
                                               If myWhoField = "Fornecedor" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Fornecedor
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                               End If
                                               If myWhoField = "Pecas" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Peça
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!EstoqueAtual), vbNullString, !EstoqueAtual)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!PrecoVenda), vbNullString, Format(!PrecoVenda, cMaskCurrency))
                                               End If
                                        Case "Orcamento_Equipamentos"
                                                   If myWhoField = "Cliente" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Cliente
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = IIf(IsNull(!Contato), vbNullString, !Contato)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 8) = IIf(IsNull(!Telefone), vbNullString, !Telefone)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 9) = IIf(IsNull(!email), vbNullString, !email)
                                                   End If
                                                   If myWhoField = "Obra" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Obras
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                   End If
                                                   If myWhoField = "Equipamentos" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Produto
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                                   End If
                                       Case "Orcamento_EquipamentosCompleto"
                                                   If myWhoField = "ID" Then
                                                         MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_OrcamentoEquipamentos
                                                         MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = !ID_OrcamentoEquipamentos
                                                         MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                                         MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                         MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                                         MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!status), vbNullString, IIf(!status, "APROVADO", "ORÇAMENTO"))
                                                   End If
                                                   If myWhoField = "Cliente" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Cliente
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = IIf(IsNull(!Contato), vbNullString, !Contato)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 8) = IIf(IsNull(!Telefone), vbNullString, !Telefone)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 9) = IIf(IsNull(!email), vbNullString, !email)
                                                   End If
                                                   If myWhoField = "Obra" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Obras
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                   End If
                                                   If myWhoField = "Equipamentos" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Produto
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                                   End If
                                         Case "VendasOrcamentosFuros"
                                                   If myWhoField = "Furos" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Furo
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Preco), 0, Format(!Preco, cMaskCurrency))
                                                   End If
                                                   If myWhoField = "OrcamentosFuros" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_OrcamentoFuros
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!NumeroFatura), vbNullString, !NumeroFatura)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!DataFatura), vbNullString, !DataFatura)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!TotalOrcamento), vbNullString, Format(!TotalOrcamento, cMaskCurrency))
                                                   End If
                                                   If myWhoField = "Cliente" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Cliente
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = IIf(IsNull(!Contato), vbNullString, !Contato)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 8) = IIf(IsNull(!Telefone), vbNullString, !Telefone)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 9) = IIf(IsNull(!email), vbNullString, !email)
                                                   End If
                                                   If myWhoField = "Obra" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Obras
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                   End If
                                        Case "FaturamentoNfe"
                                                If myWhoField = "Clientes" Then
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Cliente
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                                                End If
                                                If myWhoField = "Produtos" Then
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Produto
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                                End If
                                                If myWhoField = "Acessorios" Then
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Componente
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                                End If
                                        Case "EventosRecibos"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Cliente
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                                        Case "EventosOrdemServicoPropria"
                                               If myWhoField = "Produtos" Then
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Produto
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                                      MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                               End If
                                        Case "FinanceiroControleChequesRecebidos"
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_ControleChequesRecebidos
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!DataRegistro), vbNullString, !DataRegistro)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!NumeroCheque), vbNullString, !NumeroCheque)
                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Valor), vbNullString, Format(!Valor, cMaskCurrency))
                                        Case "FinanceiroFinanceiro"
                                                If myWhoField = "ID" Then
                                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Financas
                                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = !ID_Financas
                                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                                                If OptPesquisa(4).Value Then
                                                                    MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Objeto), vbNullString, !Objeto)
                                                                Else
                                                                   MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Documento), vbNullString, !Documento)
                                                                End If
                                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!NotaFiscal), vbNullString, !NotaFiscal)
                                                                MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = IIf(IsNull(!Valor), 0, Format(!Valor, cMaskCurrency))
                                                                If !FlagCancelado Then
                                                                         MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 8) = "CANCELADO"
                                                                Else
                                                                        If myWhoSql = "SP_Return_FinanceiroReceitas" Then
                                                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 8) = IIf(!FlagStatus, "RECEBIDO", "A RECEBER")
                                                                
                                                                        Else
                                                                             MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 8) = IIf(!FlagStatus, "PAGO", "A PAGAR")
                                                                        End If
                                                                End If
                                              End If
                                              If myWhoField = "Clientes" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Cliente
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                                              End If
                                              If myWhoField = "Fornecedores" Then
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Fornecedor
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Fantasia), vbNullString, !Fantasia)
                                              End If
                                 End Select
                                 S_FlexGridColor MSHFlexGridConsultas
                                 MSHFlexGridConsultas.AddItem vbNullString
                                 .MoveNext
                        Loop
                     End If
                End With
                rstPesquisarEventos.Close
                Set rstPesquisarEventos = Nothing
         End If
ErrFiltrar:
         S_EndOFMessage
End Sub
Private Sub DesfazerFiltro()

        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        STitle
        txtDescricao.SetFocus
       S_EndOFMessage
End Sub

Private Sub STitle()
        S_Message "Montando Grid de Eventos..."
        OptPesquisa(4).Visible = False
        Select Case myWhoForm
               Case "CadastroBancos"
                       With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 5: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Numero": .ColWidth(1) = 1220: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Nome": .ColWidth(2) = 6420: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "Agencia": .ColWidth(3) = 3520: .ColAlignment(3) = flexAlignLeftCenter
                             .Col = 4: .Text = "Conta": .ColWidth(4) = 3190: .ColAlignment(4) = flexAlignLeftCenter
                             
                        End With
                        OptPesquisa(0).Caption = "Numero"
                        OptPesquisa(1).Caption = "Nome"
                        OptPesquisa(2).Visible = False

               Case "Cadastro_Fornecedor"
                       With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 3: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Nome": .ColWidth(1) = 6520: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Apelido": .ColWidth(2) = 6400: .ColAlignment(2) = flexAlignLeftCenter
                        End With
                        OptPesquisa(0).Caption = "Nome"
                        OptPesquisa(1).Caption = "Apelido"
                        OptPesquisa(2).Visible = False
               Case "Cadastro_Mecanico"
                       With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 4: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Nome": .ColWidth(1) = 4300: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Apelido": .ColWidth(2) = 4050: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "Telefone": .ColWidth(3) = 2500: .ColAlignment(3) = flexAlignLeftCenter
                        End With
                        OptPesquisa(0).Caption = "Nome"
                        OptPesquisa(1).Caption = "Apelido"
                        OptPesquisa(2).Visible = False
                Case "Cadastro_Servicos"
                       With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 3: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Codigo": .ColWidth(1) = 1420: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Descrição": .ColWidth(2) = 9470: .ColAlignment(2) = flexAlignLeftCenter
                        End With
                        OptPesquisa(0).Caption = "Codigo"
                        OptPesquisa(1).Caption = "Descrição"
                        OptPesquisa(2).Visible = False
                Case "CadastroPecas"
                       With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 4: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Codigo": .ColWidth(1) = 1900: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Descrição": .ColWidth(2) = 6400: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "Localização": .ColWidth(3) = 4620: .ColAlignment(3) = flexAlignLeftCenter
                        End With
                        OptPesquisa(0).Caption = "Codigo"
                        OptPesquisa(1).Caption = "Descrição"
                        OptPesquisa(2).Visible = False
                Case "ConsultaFaturasEmitidas"
                         If myWhoField = "Cliente" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Nome": .ColWidth(1) = 6400: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Apelido": .ColWidth(2) = 4680: .ColAlignment(2) = flexAlignLeftCenter
                                     .Col = 3: .Text = "CNPJ": .ColWidth(3) = 1850: .ColAlignment(3) = flexAlignLeftCenter
                                End With
                         End If
                
                Case "EventosEntradaEstoque"
                       If myWhoField = "EntradaEstoque" Then
                       
                       Else
                            With MSHFlexGridConsultas
                                  .Clear: .Rows = 2: .Cols = 3: .Row = 0
                                  .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                  .Col = 1: .Text = "Codigo": .ColWidth(1) = 2500: .ColAlignment(1) = flexAlignLeftCenter
                                  .Col = 2: .Text = "Descrição": .ColWidth(2) = 10420: .ColAlignment(2) = flexAlignLeftCenter
                             End With
                             OptPesquisa(0).Caption = "Codigo"
                             OptPesquisa(1).Caption = "Descrição"
                             OptPesquisa(2).Visible = False
                       End If
               Case "EventosBoletos"
                          With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 4: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Nome": .ColWidth(1) = 5800: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Apelido": .ColWidth(2) = 4730: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "CNPJ": .ColWidth(3) = 2400: .ColAlignment(3) = flexAlignLeftCenter
                           End With
                           OptPesquisa(0).Caption = "CNPJ"
                           OptPesquisa(1).Caption = "Fantasia"
                           OptPesquisa(2).Caption = "Nome"
               Case "EventosOrdemServico"
                            With MSHFlexGridConsultas
                                  .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                  .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                  .Col = 1: .Text = "Contrato": .ColWidth(1) = 1470: .ColAlignment(1) = flexAlignLeftCenter
                                  .Col = 2: .Text = "Equipamento": .ColWidth(2) = 5420: .ColAlignment(2) = flexAlignLeftCenter
                                  .Col = 3: .Text = "Cliente": .ColWidth(3) = 6040: .ColAlignment(3) = flexAlignLeftCenter
                             End With
                             OptPesquisa(0).Caption = "Contrato"
                             OptPesquisa(1).Caption = "Equipamento"
                             OptPesquisa(2).Caption = "Cliente"
                      
               Case "TabelaNaturezaOperacao"
                             With MSHFlexGridConsultas
                                  .Clear: .Rows = 2: .Cols = 3: .Row = 0
                                  .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                  .Col = 1: .Text = "Codigo": .ColWidth(1) = 1420: .ColAlignment(1) = flexAlignLeftCenter
                                  .Col = 2: .Text = "Descrição": .ColWidth(2) = 9420: .ColAlignment(2) = flexAlignLeftCenter
                             End With
                             OptPesquisa(0).Caption = "Codigo"
                             OptPesquisa(1).Caption = "Descrição"
                             OptPesquisa(2).Visible = False
               Case "Vendas_CadastroFuros"
                       With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 4: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Codigo": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Descrição": .ColWidth(2) = 7840: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "Valor": .ColWidth(3) = 2000: .ColAlignment(3) = flexAlignRightCenter
                        End With
                        OptPesquisa(0).Caption = "Codigo"
                        OptPesquisa(1).Caption = "Descrição"
                        OptPesquisa(2).Visible = False
           
               Case "VendasAcessoriosProdutos"
                       With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 3: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Codigo": .ColWidth(1) = 2800: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Descricao": .ColWidth(2) = 11560: .ColAlignment(2) = flexAlignLeftCenter
                        End With
                        OptPesquisa(0).Caption = "Codigo"
                        OptPesquisa(1).Caption = "Descrição"
                        OptPesquisa(2).Visible = False
               Case "VendasProdutos"
                    If OptPesquisa(2).Value Then
                        With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 5: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Codigo": .ColWidth(1) = 2500: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Descricao": .ColWidth(2) = 5120: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "Patrimonio": .ColWidth(3) = 1820: .ColAlignment(3) = flexAlignLeftCenter
                             .Col = 4: .Text = "Cliente": .ColWidth(4) = 3500: .ColAlignment(4) = flexAlignLeftCenter
                        End With
                    Else
                       With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 3: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Codigo": .ColWidth(1) = 2800: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Descricao": .ColWidth(2) = 10120: .ColAlignment(2) = flexAlignLeftCenter
                        End With
                    End If
                        OptPesquisa(0).Caption = "Codigo"
                        OptPesquisa(1).Caption = "Descrição"
                        OptPesquisa(2).Caption = "Patrimônio"
                        
               Case "CadastroClientes"
                        With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 4: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Nome": .ColWidth(1) = 5800: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Apelido": .ColWidth(2) = 4730: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "CNPJ": .ColWidth(3) = 2400: .ColAlignment(3) = flexAlignLeftCenter
                        End With
                      
               Case "VendasObra"
                        With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 4: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Cliente": .ColWidth(1) = 5000: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Obra": .ColWidth(2) = 4200: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "Endereço": .ColWidth(3) = 5180: .ColAlignment(3) = flexAlignLeftCenter
                        End With
                        OptPesquisa(0).Caption = "Cliente"
                        OptPesquisa(1).Caption = "Obra"
                        OptPesquisa(2).Caption = "Endereço"
             Case "VendasRepresentante"
                       With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 3: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Nome": .ColWidth(1) = 6500: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Apelido": .ColWidth(2) = 6430: .ColAlignment(2) = flexAlignLeftCenter
                        End With
                        OptPesquisa(0).Caption = "Nome"
                        OptPesquisa(1).Caption = "Apelido"
                        OptPesquisa(2).Visible = False
             Case "VendasTransportadora"
                       With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 3: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Nome": .ColWidth(1) = 6500: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Apelido": .ColWidth(2) = 6430: .ColAlignment(2) = flexAlignLeftCenter
                        End With
                        OptPesquisa(0).Caption = "Nome"
                        OptPesquisa(1).Caption = "Apelido"
                        OptPesquisa(2).Visible = False
              Case "EventosAjusteEstoque"
                    If myWhoField = "Produtos" Then
                        With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 4: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Codigo": .ColWidth(1) = 1900: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Descrição": .ColWidth(2) = 6400: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "Localização": .ColWidth(3) = 4620: .ColAlignment(3) = flexAlignLeftCenter
                        End With
                        OptPesquisa(0).Caption = "Codigo"
                        OptPesquisa(1).Caption = "Descrição"
                        OptPesquisa(2).Visible = False
                    Else
                        With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 6: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Lancto.": .ColWidth(1) = 1500: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Data": .ColWidth(2) = 1500: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "Codigo": .ColWidth(3) = 1900: .ColAlignment(3) = flexAlignLeftCenter
                             .Col = 4: .Text = "Descrição": .ColWidth(4) = 6030: .ColAlignment(4) = flexAlignLeftCenter
                             .Col = 5: .Text = "Tipo Ajuste": .ColWidth(5) = 2000: .ColAlignment(5) = flexAlignLeftCenter
                        End With
                        OptPesquisa(0).Caption = "Data"
                        OptPesquisa(1).Caption = "Peça"
                        OptPesquisa(2).Visible = False
                    End If
              Case "VendasOrcamentos"
                         If myWhoField = "Cliente" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Nome": .ColWidth(1) = 6400: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Apelido": .ColWidth(2) = 4680: .ColAlignment(2) = flexAlignLeftCenter
                                     .Col = 3: .Text = "CNPJ": .ColWidth(3) = 1850: .ColAlignment(3) = flexAlignLeftCenter
                                End With
                         End If
                         If myWhoField = "Equipamentos" Then
                                With MSHFlexGridConsultas
                                            .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                            .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                            .Col = 1: .Text = "Codigo": .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignLeftCenter
                                            .Col = 2: .Text = "Descricao": .ColWidth(2) = 7930: .ColAlignment(2) = flexAlignLeftCenter
                                            .Col = 3: .Text = "Patrimonio": .ColWidth(3) = 3000: .ColAlignment(3) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Descrição"
                                OptPesquisa(2).Caption = "Patrimonio"
                        End If
                        If myWhoField = "Acessorios" Then
                               With MSHFlexGridConsultas
                                            .Clear: .Rows = 2: .Cols = 3: .Row = 0
                                            .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                            .Col = 1: .Text = "Codigo": .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignLeftCenter
                                            .Col = 2: .Text = "Descricao": .ColWidth(2) = 10930: .ColAlignment(2) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Descrição"
                                OptPesquisa(2).Visible = False
                        
                        End If
               Case "VendasOrcamentosRenovacao"
                                With MSHFlexGridConsultas
                                            .Clear: .Rows = 2: .Cols = 8: .Row = 0
                                            .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                            .Col = 1: .Text = "Pedido": .ColWidth(1) = 900: .ColAlignment(1) = flexAlignCenterCenter
                                            .Col = 2: .Text = "Data": .ColWidth(2) = 1100: .ColAlignment(2) = flexAlignCenterCenter
                                            .Col = 3: .Text = "Cliente": .ColWidth(3) = 4000: .ColAlignment(3) = flexAlignLeftCenter
                                            .Col = 4: .Text = "Obra": .ColWidth(4) = 3420: .ColAlignment(4) = flexAlignLeftCenter
                                            .Col = 5: .Text = "Fatura": .ColWidth(5) = 1000: .ColAlignment(5) = flexAlignCenterCenter
                                            .Col = 6: .Text = "Contrato": .ColWidth(6) = 1100: .ColAlignment(6) = flexAlignCenterCenter
                                            .Col = 7: .Text = "Status": .ColWidth(7) = 1410: .ColAlignment(7) = flexAlignCenterCenter
                                End With
                                OptPesquisa(0).Caption = "Cliente"
                                OptPesquisa(0).Value = True
                                OptPesquisa(1).Visible = False
                                OptPesquisa(2).Visible = False
              Case "Orcamento_Manutencao"
                  If myWhoField = "Cliente" Then
                        With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 10: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Nome": .ColWidth(1) = 6700: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Apelido": .ColWidth(2) = 4000: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "CNPJ": .ColWidth(3) = 2220: .ColAlignment(3) = flexAlignLeftCenter
                             .Col = 4: .Text = "Endereco": .ColWidth(4) = 0
                             .Col = 5: .Text = "Bairro": .ColWidth(5) = 0
                             .Col = 6: .Text = "Cidade": .ColWidth(6) = 0
                             .Col = 7: .Text = "Contato": .ColWidth(7) = 0
                             .Col = 8: .Text = "Telefone": .ColWidth(8) = 0
                             .Col = 9: .Text = "Email": .ColWidth(9) = 0
                        End With
                  End If
                  If myWhoField = "Obra" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Cliente": .ColWidth(1) = 4800: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Obra": .ColWidth(2) = 5130: .ColAlignment(2) = flexAlignLeftCenter
                                     .Col = 3: .Text = "Apelido": .ColWidth(3) = 3000: .ColAlignment(3) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Cliente"
                                OptPesquisa(1).Caption = "Obra"
                                OptPesquisa(1).Value = True
                                OptPesquisa(2).Visible = False
                   End If
                   
              Case "VendasDevolucaoParcialEquipamentos"
                         With MSHFlexGridConsultas
                                 .Clear: .Rows = 2: .Cols = 5: .Row = 0
                                 .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                 .Col = 1: .Text = "Codigo": .ColWidth(1) = 1200: .ColAlignment(1) = flexAlignLeftCenter
                                 .Col = 2: .Text = "Contrato": .ColWidth(2) = 1500: .ColAlignment(2) = flexAlignLeftCenter
                                 .Col = 3: .Text = "Cliente": .ColWidth(3) = 5000: .ColAlignment(3) = flexAlignLeftCenter
                                 .Col = 4: .Text = "Obra": .ColWidth(4) = 5230: .ColAlignment(4) = flexAlignLeftCenter
                                 
                         End With
                         If myWhoField = "Patrimonio" Then
                                OptPesquisa(0).Caption = "Patrimonio"
                                OptPesquisa(0).Value = True
                                OptPesquisa(1).Visible = False
                                OptPesquisa(2).Visible = False
                          Else
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Contrato"
                                OptPesquisa(2).Caption = "Cliente"
                          End If
              Case "VendasSubstituicaoEquipamentos"
                                With MSHFlexGridConsultas
                                        .Clear: .Rows = 2: .Cols = 7: .Row = 0
                                        .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                        .Col = 1: .Text = "Codigo": .ColWidth(1) = 900: .ColAlignment(1) = flexAlignLeftCenter
                                        .Col = 2: .Text = "Data": .ColWidth(2) = 1100: .ColAlignment(2) = flexAlignLeftCenter
                                        .Col = 3: .Text = "Contrato": .ColWidth(3) = 1000: .ColAlignment(3) = flexAlignLeftCenter
                                        .Col = 4: .Text = "Cliente": .ColWidth(4) = 4500: .ColAlignment(4) = flexAlignLeftCenter
                                        .Col = 5: .Text = "Obra": .ColWidth(5) = 4000: .ColAlignment(5) = flexAlignLeftCenter
                                        .Col = 6: .Text = "Status": .ColWidth(6) = 1430: .ColAlignment(6) = flexAlignCenterCenter
                                        
                                End With
                                If myWhoField = "Patrimonio" Then
                                        OptPesquisa(0).Caption = "Patrimonio"
                                        OptPesquisa(0).Value = True
                                        OptPesquisa(1).Visible = False
                                        OptPesquisa(2).Visible = False
                                Else
                                        OptPesquisa(0).Caption = "Codigo"
                                        OptPesquisa(1).Caption = "Contrato"
                                        OptPesquisa(2).Caption = "Cliente"
                                 End If
              Case "Orcamento_Equipamentos"
                         If myWhoField = "Cliente" Then
                               With MSHFlexGridConsultas
                                         .Clear: .Rows = 2: .Cols = 10: .Row = 0
                                         .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                         .Col = 1: .Text = "Nome": .ColWidth(1) = 6400: .ColAlignment(1) = flexAlignLeftCenter
                                         .Col = 2: .Text = "Apelido": .ColWidth(2) = 2680: .ColAlignment(2) = flexAlignLeftCenter
                                         .Col = 3: .Text = "CNPJ": .ColWidth(3) = 1800: .ColAlignment(3) = flexAlignLeftCenter
                                         .Col = 4: .Text = "Endereco": .ColWidth(4) = 0
                                         .Col = 5: .Text = "Bairro": .ColWidth(5) = 0
                                         .Col = 6: .Text = "Cidade": .ColWidth(6) = 0
                                         .Col = 7: .Text = "Contato": .ColWidth(7) = 0
                                         .Col = 8: .Text = "Telefone": .ColWidth(8) = 0
                                         .Col = 9: .Text = "Email": .ColWidth(9) = 0
                                End With
                                OptPesquisa(0).Caption = "CNPJ"
                                OptPesquisa(1).Caption = "Fantasia"
                                OptPesquisa(2).Caption = "Nome"
                        End If
                        If myWhoField = "Obra" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Cliente": .ColWidth(1) = 3800: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Obra": .ColWidth(2) = 4400: .ColAlignment(2) = flexAlignLeftCenter
                                     .Col = 3: .Text = "Apelido": .ColWidth(3) = 2680: .ColAlignment(3) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Cliente"
                                OptPesquisa(1).Caption = "Obra"
                                OptPesquisa(1).Value = True
                                OptPesquisa(2).Visible = False
                        End If
                        If myWhoField = "Equipamentos" Then
                                With MSHFlexGridConsultas
                                      .Clear: .Rows = 2: .Cols = 3: .Row = 0
                                      .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                      .Col = 1: .Text = "Codigo": .ColWidth(1) = 1800: .ColAlignment(1) = flexAlignLeftCenter
                                      .Col = 2: .Text = "Descricao": .ColWidth(2) = 9040: .ColAlignment(2) = flexAlignLeftCenter
                                 End With
                                 OptPesquisa(0).Caption = "Codigo"
                                 OptPesquisa(1).Caption = "Descrição"
                                 OptPesquisa(2).Visible = False
                       End If
               Case "Orcamento_EquipamentosCompleto"
                         If myWhoField = "ID" Then
                              With MSHFlexGridConsultas
                                         .Clear: .Rows = 2: .Cols = 6: .Row = 0
                                         .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                         .Col = 1: .Text = "Orçamento": .ColWidth(1) = 1200: .ColAlignment(1) = flexAlignLeftCenter
                                         .Col = 2: .Text = "Data": .ColWidth(2) = 2000: .ColAlignment(2) = flexAlignLeftCenter
                                         .Col = 3: .Text = "Cliente": .ColWidth(3) = 4000: .ColAlignment(3) = flexAlignLeftCenter
                                         .Col = 4: .Text = "Obra": .ColWidth(4) = 3930: .ColAlignment(4) = flexAlignLeftCenter
                                         .Col = 5: .Text = "Status": .ColWidth(5) = 1800: .ColAlignment(5) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Data"
                                OptPesquisa(1).Caption = "Cliente"
                                OptPesquisa(2).Caption = "Obra"
                         End If
                         If myWhoField = "Cliente" Then
                               With MSHFlexGridConsultas
                                         .Clear: .Rows = 2: .Cols = 10: .Row = 0
                                         .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                         .Col = 1: .Text = "Nome": .ColWidth(1) = 6400: .ColAlignment(1) = flexAlignLeftCenter
                                         .Col = 2: .Text = "Apelido": .ColWidth(2) = 4730: .ColAlignment(2) = flexAlignLeftCenter
                                         .Col = 3: .Text = "CNPJ": .ColWidth(3) = 1800: .ColAlignment(3) = flexAlignLeftCenter
                                         .Col = 4: .Text = "Endereco": .ColWidth(4) = 0
                                         .Col = 5: .Text = "Bairro": .ColWidth(5) = 0
                                         .Col = 6: .Text = "Cidade": .ColWidth(6) = 0
                                         .Col = 7: .Text = "Contato": .ColWidth(7) = 0
                                         .Col = 8: .Text = "Telefone": .ColWidth(8) = 0
                                         .Col = 9: .Text = "Email": .ColWidth(9) = 0
                                End With
                                OptPesquisa(0).Caption = "CNPJ"
                                OptPesquisa(1).Caption = "Fantasia"
                                OptPesquisa(2).Caption = "Nome"
                        End If
                        If myWhoField = "Obra" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Cliente": .ColWidth(1) = 3800: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Obra": .ColWidth(2) = 4400: .ColAlignment(2) = flexAlignLeftCenter
                                     .Col = 3: .Text = "Apelido": .ColWidth(3) = 2680: .ColAlignment(3) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Cliente"
                                OptPesquisa(1).Caption = "Obra"
                                OptPesquisa(1).Value = True
                                OptPesquisa(2).Visible = False
                        End If
                        If myWhoField = "Equipamentos" Then
                                With MSHFlexGridConsultas
                                      .Clear: .Rows = 2: .Cols = 3: .Row = 0
                                      .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                      .Col = 1: .Text = "Codigo": .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignLeftCenter
                                      .Col = 2: .Text = "Descricao": .ColWidth(2) = 10940: .ColAlignment(2) = flexAlignLeftCenter
                                 End With
                                 OptPesquisa(0).Caption = "Codigo"
                                 OptPesquisa(1).Caption = "Descrição"
                                 OptPesquisa(2).Visible = False
                       End If
              Case "VendasOrcamentosFuros"
                         If myWhoField = "OrcamentosFuros" Then
                               With MSHFlexGridConsultas
                                         .Clear: .Rows = 2: .Cols = 6: .Row = 0
                                         .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                         .Col = 1: .Text = "Cliente": .ColWidth(1) = 6400: .ColAlignment(1) = flexAlignLeftCenter
                                         .Col = 2: .Text = "Data": .ColWidth(2) = 2680: .ColAlignment(2) = flexAlignLeftCenter
                                         .Col = 3: .Text = "Fatura": .ColWidth(3) = 2680: .ColAlignment(3) = flexAlignLeftCenter
                                         .Col = 4: .Text = "Contrato": .ColWidth(4) = 1800: .ColAlignment(4) = flexAlignLeftCenter
                                         .Col = 5: .Text = "Valor": .ColWidth(5) = 1800: .ColAlignment(5) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Fatura"
                                OptPesquisa(1).Caption = "Cliente"
                                OptPesquisa(2).Caption = "Contrato"
                          End If
                         If myWhoField = "Furos" Then
                               With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Codigo": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Descrição": .ColWidth(2) = 7840: .ColAlignment(2) = flexAlignLeftCenter
                                     .Col = 3: .Text = "Valor": .ColWidth(3) = 2000: .ColAlignment(3) = flexAlignRightCenter
                                End With
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Descrição"
                                OptPesquisa(2).Visible = False
                        End If
                        If myWhoField = "Cliente" Then
                               With MSHFlexGridConsultas
                                         .Clear: .Rows = 2: .Cols = 10: .Row = 0
                                         .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                         .Col = 1: .Text = "Nome": .ColWidth(1) = 6200: .ColAlignment(1) = flexAlignLeftCenter
                                         .Col = 2: .Text = "Apelido": .ColWidth(2) = 4680: .ColAlignment(2) = flexAlignLeftCenter
                                         .Col = 3: .Text = "CNPJ": .ColWidth(3) = 2000: .ColAlignment(3) = flexAlignLeftCenter
                                         .Col = 4: .Text = "Endereco": .ColWidth(4) = 0
                                         .Col = 5: .Text = "Bairro": .ColWidth(5) = 0
                                         .Col = 6: .Text = "Cidade": .ColWidth(6) = 0
                                         .Col = 7: .Text = "Contato": .ColWidth(7) = 0
                                         .Col = 8: .Text = "Telefone": .ColWidth(8) = 0
                                         .Col = 9: .Text = "Email": .ColWidth(9) = 0
                                End With
                                OptPesquisa(0).Caption = "CNPJ"
                                OptPesquisa(1).Caption = "Fantasia"
                                OptPesquisa(2).Caption = "Nome"
                        End If
                        If myWhoField = "Obra" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Cliente": .ColWidth(1) = 3800: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Obra": .ColWidth(2) = 4400: .ColAlignment(2) = flexAlignLeftCenter
                                     .Col = 3: .Text = "Apelido": .ColWidth(3) = 2680: .ColAlignment(3) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Cliente"
                                OptPesquisa(1).Caption = "Obra"
                                OptPesquisa(1).Value = True
                                OptPesquisa(2).Visible = False
                        End If
              Case "ManutencaoOSInterna"
                     If myWhoField = "OrdemServiço" Then
                               With MSHFlexGridConsultas
                                         .Clear: .Rows = 2: .Cols = 7: .Row = 0
                                         .Col = 0: .Text = "": .ColWidth(0) = 0
                                         .Col = 1: .Text = "O.S.": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignLeftCenter
                                         .Col = 2: .Text = "Data": .ColWidth(2) = 1500: .ColAlignment(2) = flexAlignLeftCenter
                                         .Col = 3: .Text = "Codigo": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignLeftCenter
                                         .Col = 4: .Text = "Equipamento": .ColWidth(4) = 5000: .ColAlignment(4) = flexAlignLeftCenter
                                         .Col = 5: .Text = "Patrimonio": .ColWidth(5) = 2000: .ColAlignment(5) = flexAlignLeftCenter
                                         .Col = 6: .Text = "Status": .ColWidth(6) = 1930: .ColAlignment(6) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Status"
                                OptPesquisa(1).Caption = "Equipamento"
                                OptPesquisa(2).Caption = "Patrimonio"
                      End If
                   
                      If myWhoField = "Equipamento" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 3: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Codigo": .ColWidth(1) = 2800: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Descricao": .ColWidth(2) = 11040: .ColAlignment(2) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Descrição"
                                OptPesquisa(2).Caption = "Patrimônio"
                      End If
                      If myWhoField = "Pecas" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 5: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Codigo": .ColWidth(1) = 1500: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Descrição": .ColWidth(2) = 8130: .ColAlignment(2) = flexAlignLeftCenter
                                     .Col = 3: .Text = "Estoque": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignLeftCenter
                                     .Col = 4: .Text = "Valor": .ColWidth(4) = 1800: .ColAlignment(4) = flexAlignRightCenter
                                End With
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Descrição"
                                OptPesquisa(2).Visible = False
                        End If
                        If myWhoField = "Servicos" Then
                                 With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Codigo": .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Descrição": .ColWidth(2) = 8930: .ColAlignment(2) = flexAlignLeftCenter
                                     .Col = 3: .Text = "Valor": .ColWidth(3) = 2000: .ColAlignment(3) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Descrição"
                                OptPesquisa(2).Visible = False
                        End If
              Case "ManutencaoOSTerceiros"
                      If myWhoField = "OrdemServiço" Then
                               With MSHFlexGridConsultas
                                         .Clear: .Rows = 2: .Cols = 6: .Row = 0
                                         .Col = 0: .Text = "": .ColWidth(0) = 0
                                         .Col = 1: .Text = "O.S.": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignLeftCenter
                                         .Col = 2: .Text = "Data": .ColWidth(2) = 1100: .ColAlignment(2) = flexAlignLeftCenter
                                         .Col = 3: .Text = "Cliente": .ColWidth(3) = 4980: .ColAlignment(3) = flexAlignLeftCenter
                                         .Col = 4: .Text = "Equipamento": .ColWidth(4) = 4300: .ColAlignment(4) = flexAlignLeftCenter
                                         .Col = 5: .Text = "Status": .ColWidth(5) = 1530: .ColAlignment(5) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Status"
                                OptPesquisa(1).Caption = "Cliente"
                                OptPesquisa(2).Caption = "Equipamento"
                      
                      End If
                      If myWhoField = "Cliente" Then
                               With MSHFlexGridConsultas
                                         .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                         .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                         .Col = 1: .Text = "Nome": .ColWidth(1) = 6400: .ColAlignment(1) = flexAlignLeftCenter
                                         .Col = 2: .Text = "Apelido": .ColWidth(2) = 4530: .ColAlignment(2) = flexAlignLeftCenter
                                         .Col = 3: .Text = "CNPJ": .ColWidth(3) = 2000: .ColAlignment(3) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "CNPJ"
                                OptPesquisa(1).Caption = "Fantasia"
                                OptPesquisa(2).Caption = "Nome"
                      End If
                      If myWhoField = "Equipamento" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 3: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Codigo": .ColWidth(1) = 2800: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Descricao": .ColWidth(2) = 11040: .ColAlignment(2) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Descrição"
                                OptPesquisa(2).Caption = "Patrimônio"
                      End If
                      If myWhoField = "Pecas" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 5: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Codigo": .ColWidth(1) = 1420: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Descrição": .ColWidth(2) = 8190: .ColAlignment(2) = flexAlignLeftCenter
                                     .Col = 3: .Text = "Estoque": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignLeftCenter
                                     .Col = 4: .Text = "Valor": .ColWidth(4) = 1800: .ColAlignment(4) = flexAlignRightCenter
                                End With
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Descrição"
                                OptPesquisa(2).Visible = False
                        End If
                        If myWhoField = "Servicos" Then
                                 With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Codigo": .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Descrição": .ColWidth(2) = 8930: .ColAlignment(2) = flexAlignLeftCenter
                                     .Col = 3: .Text = "Valor": .ColWidth(3) = 2000: .ColAlignment(3) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Descrição"
                                OptPesquisa(2).Visible = False
                        End If
              Case "ManutencaoPedidosCompra"
                      If myWhoField = "PedidoCompras" Then
                               With MSHFlexGridConsultas
                                         .Clear: .Rows = 2: .Cols = 7: .Row = 0
                                         .Col = 0: .Text = "": .ColWidth(0) = 0
                                         .Col = 1: .Text = "Pedido": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignLeftCenter
                                         .Col = 2: .Text = "Data": .ColWidth(2) = 1200: .ColAlignment(2) = flexAlignLeftCenter
                                         .Col = 3: .Text = "Fornecedor": .ColWidth(3) = 4670: .ColAlignment(3) = flexAlignLeftCenter
                                         .Col = 4: .Text = "Aprovador Por": .ColWidth(4) = 2550: .ColAlignment(4) = flexAlignLeftCenter
                                         .Col = 5: .Text = "Valor": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignRightCenter
                                         .Col = 6: .Text = "Status": .ColWidth(6) = 2000: .ColAlignment(6) = flexAlignLeftCenter
                                End With
                                'OptPesquisa(0).Caption = "Pedido"
                                OptPesquisa(0).Visible = False
                                OptPesquisa(1).Caption = "Fornecedor"
                                OptPesquisa(2).Caption = "Status"
                      
                      End If
                      If myWhoField = "Fornecedor" Then
                               With MSHFlexGridConsultas
                                         .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                         .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                         .Col = 1: .Text = "Nome": .ColWidth(1) = 6000: .ColAlignment(1) = flexAlignLeftCenter
                                         .Col = 2: .Text = "Apelido": .ColWidth(2) = 4720: .ColAlignment(2) = flexAlignLeftCenter
                                         .Col = 3: .Text = "CNPJ": .ColWidth(3) = 2200: .ColAlignment(3) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "CNPJ"
                                OptPesquisa(1).Caption = "Fantasia"
                                OptPesquisa(2).Caption = "Nome"
                      End If
                      
                      If myWhoField = "Pecas" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 5: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Codigo": .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Descrição": .ColWidth(2) = 7130: .ColAlignment(2) = flexAlignLeftCenter
                                     .Col = 3: .Text = "Estoque": .ColWidth(3) = 1900: .ColAlignment(3) = flexAlignLeftCenter
                                     .Col = 4: .Text = "Valor": .ColWidth(4) = 1900: .ColAlignment(4) = flexAlignRightCenter
                                End With
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Descrição"
                                OptPesquisa(2).Visible = False
                        End If
              Case "FaturamentoNfe"
                       If myWhoField = "Clientes" Then
                               With MSHFlexGridConsultas
                                         .Clear: .Rows = 2: .Cols = 4: .Row = 0
                                         .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                         .Col = 1: .Text = "Nome": .ColWidth(1) = 6400: .ColAlignment(1) = flexAlignLeftCenter
                                         .Col = 2: .Text = "Apelido": .ColWidth(2) = 4730: .ColAlignment(2) = flexAlignLeftCenter
                                         .Col = 3: .Text = "CNPJ": .ColWidth(3) = 1800: .ColAlignment(3) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "CNPJ"
                                OptPesquisa(1).Caption = "Fantasia"
                                OptPesquisa(2).Caption = "Nome"
                        End If
                        If myWhoField = "Produtos" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 3: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Codigo": .ColWidth(1) = 2500: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Descrição": .ColWidth(2) = 10420: .ColAlignment(2) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Descrição"
                                OptPesquisa(2).Caption = "Patrimônio"
                        End If
                        If myWhoField = "Acessorios" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 3: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Codigo": .ColWidth(1) = 1800: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Descricao": .ColWidth(2) = 9040: .ColAlignment(2) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Descrição"
                                OptPesquisa(2).Visible = False
                        End If
                Case "EventosRecibos"
                        With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 4: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Nome": .ColWidth(1) = 6400: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Apelido": .ColWidth(2) = 2680: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "CNPJ": .ColWidth(3) = 1800: .ColAlignment(3) = flexAlignLeftCenter
                        End With
               Case "EventosOrdemServicoPropria"
                        If myWhoField = "Produtos" Then
                                With MSHFlexGridConsultas
                                     .Clear: .Rows = 2: .Cols = 3: .Row = 0
                                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                                     .Col = 1: .Text = "Codigo": .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignLeftCenter
                                     .Col = 2: .Text = "Descricao": .ColWidth(2) = 12040: .ColAlignment(2) = flexAlignLeftCenter
                                End With
                                OptPesquisa(0).Caption = "Codigo"
                                OptPesquisa(1).Caption = "Descrição"
                                OptPesquisa(2).Caption = "Patrimônio"
                        End If
               Case "FinanceiroControleChequesRecebidos"
                        With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 5: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Data": .ColWidth(1) = 1200: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Cliente": .ColWidth(2) = 6000: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "Cheque": .ColWidth(3) = 1800: .ColAlignment(3) = flexAlignLeftCenter
                             .Col = 4: .Text = "Valor": .ColWidth(4) = 1800: .ColAlignment(4) = flexAlignLeftCenter
                        End With
                        OptPesquisa(0).Caption = "Data"
                        OptPesquisa(1).Caption = "Cliente"
                        OptPesquisa(2).Caption = "Cheque"
               Case "FinanceiroFinanceiro"
                   If myWhoField = "ID" Then
                        With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 9: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Lancto.": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = IIf(myWhoSql = "SP_Return_FinanceiroReceitas", "Cliente", "Fornecedor"): .ColWidth(2) = 3840: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "Data": .ColWidth(3) = 1200: .ColAlignment(3) = flexAlignCenterCenter
                             .Col = 4: .Text = "Vencimento": .ColWidth(4) = 1400: .ColAlignment(4) = flexAlignCenterCenter
                             .Col = 5: .Text = IIf(OptPesquisa(4).Value = False, "Documento", "Objeto"): .ColWidth(5) = 1400: .ColAlignment(5) = flexAlignLeftCenter
                             .Col = 6: .Text = IIf(myWhoSql = "SP_Return_FinanceiroReceitas", "Fatura", "Nota Fiscal"): .ColWidth(6) = 1300: .ColAlignment(6) = flexAlignLeftCenter
                             .Col = 7: .Text = "Valor": .ColWidth(7) = 1350: .ColAlignment(7) = flexAlignRightCenter
                             .Col = 8: .Text = "Status": .ColWidth(8) = 1440: .ColAlignment(8) = flexAlignLeftCenter
                        End With
                        OptPesquisa(0).Caption = "Documento"
                        OptPesquisa(1).Caption = IIf(myWhoSql = "SP_Return_FinanceiroReceitas", "Cliente", "Fornecedor")
                        OptPesquisa(2).Caption = "Vencimento"
                        OptPesquisa(3).Visible = True
                        OptPesquisa(3).Caption = IIf(myWhoSql = "SP_Return_FinanceiroReceitas", "Fatura", "Nota Fiscal")
                        OptPesquisa(4).Visible = True
                  End If
                  If myWhoField = "Fornecedores" Then
                       With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 3: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Nome": .ColWidth(1) = 7360: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Apelido": .ColWidth(2) = 7000: .ColAlignment(2) = flexAlignLeftCenter
                        End With
                        OptPesquisa(0).Caption = "Nome"
                        OptPesquisa(1).Caption = "Apelido"
                        OptPesquisa(2).Visible = False
                   End If
                   If myWhoField = "Clientes" Then
                        With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 4: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Nome": .ColWidth(1) = 7250: .ColAlignment(1) = flexAlignLeftCenter
                             .Col = 2: .Text = "Apelido": .ColWidth(2) = 4730: .ColAlignment(2) = flexAlignLeftCenter
                             .Col = 3: .Text = "CNPJ": .ColWidth(3) = 2400: .ColAlignment(3) = flexAlignLeftCenter
                        End With
                   End If
        End Select
        S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Function FInicializador(aField As String) As Boolean
        Dim Flag As Boolean
        Let Flag = True
End Function

Private Sub ComboClienteConsulta_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_CenterFormsSon HBSLoc, Me, 800
        S_BackColor Me
        Me.Top = 60
        Show
        STitle
        FlagPesquisar = False
        txtDescricao.SetFocus
errGoForm_Load:
        S_EndOFMessage
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 0: SToExit
               Case 1: FlagPesquisar = True: FiltrarLctos
               Case 2: DesfazerFiltro
        End Select
End Sub


Private Sub MSHFlexGridConsultas_DblClick()
        If MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0) <> vbNullString Then
        
              Select Case myWhoForm
                   Case "CadastroBancos"
                         CadastroBancos.txtAutomatico = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "Cadastro_Fornecedor"
                        Cadastro_Fornecedor.txtAutomatico = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "Cadastro_Mecanico"
                        Cadastro_Mecanico.txtAutomatico = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "Cadastro_Servicos"
                        Cadastro_Servicos.txtAutomatico = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "CadastroPecas"
                        CadastroPecas.txtAutomatico = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "EventosAjusteEstoque"
                         If myWhoField = "Produtos" Then
                                EventosAjusteEstoque.TxtProduto.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                                EventosAjusteEstoque.TxtProduto.SetFocus
                         Else
                               EventosAjusteEstoque.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                         End If
                   Case "ConsultaFaturasEmitidas"
                         ConsultaFaturasEmitidas.txtIDCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                         ConsultaFaturasEmitidas.txtCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                         
                   Case "VendasAcessoriosProdutos"
                        VendasAcessoriosProdutos.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "Vendas_CadastroFuros"
                        Vendas_CadastroFuros.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "VendasProdutos"
                          If myWhoField = "Equipamentos" Then
                                VendasProdutos.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                          Else
                               VendasProdutos.MSHFlexGridAcessorios.TextMatrix(VendasProdutos.MSHFlexGridAcessorios.Rows - 1, 1) = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                               VendasProdutos.MSHFlexGridAcessorios.SetFocus
                          End If
                   Case "CadastroClientes"
                          CadastroClientes.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "VendasRepresentante"
                          VendasRepresentante.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "VendasObra"
                          VendasObra.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "VendasTransportadora"
                          VendasTransportadora.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "TabelaNaturezaOperacao"
                          TabelaNaturezaOperacao.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                  Case "VendasOrcamentos"
                        If myWhoField = "Cliente" Then VendasOrcamentos.ComboCliente.id = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0): VendasOrcamentos.ComboCliente.SetFocus
                               
                        If myWhoField = "Equipamentos" Then
                            VendasOrcamentos.MSHFlexGridOrcamento.TextMatrix(VendasOrcamentos.MSHFlexGridOrcamento.Rows - 1, 1) = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                            VendasOrcamentos.MSHFlexGridOrcamento.TextMatrix(VendasOrcamentos.MSHFlexGridOrcamento.Rows - 1, 2) = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 2)
                            If MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 3) <> "" Then
                                   VendasOrcamentos.MSHFlexGridOrcamento.TextMatrix(VendasOrcamentos.MSHFlexGridOrcamento.Rows - 1, 3) = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 3)
                                   VendasOrcamentos.MSHFlexGridOrcamento.Row = VendasOrcamentos.MSHFlexGridOrcamento.Rows - 1
                                   VendasOrcamentos.MSHFlexGridOrcamento.Col = 3
                                   VendasOrcamentos.MSHFlexGridOrcamento.SetFocus
                            End If
                        End If
                        If myWhoField = "Acessorios" Then VendasOrcamentos.MSHFlexGridAcessorios.TextMatrix(VendasOrcamentos.MSHFlexGridAcessorios.Rows - 1, 1) = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                  Case "VendasOrcamentosRenovacao"
                        VendasOrcamentosRenovacao.txtContratoRenovar.Text = Left(MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 6), 5)
                        VendasOrcamentosRenovacao.txtContratoRenovar.SetFocus
                  Case "EventosEntradaEstoque"
                        If myWhoField = "EntradaEstoque" Then
                        
                        Else
                             EventosEntradaEstoque.txtPeca.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                        End If
                  Case "EventosBoletos"
                         EventosBoletos.txtIDCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                         EventosBoletos.txtCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 2)
                         EventosBoletos.ComboSubGrupo.SetFocus
                  Case "EventosOrdemServico"
                        EventosOrdemServico.txtIDOrdemServico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                  Case "EventosOrdemServicoPropria"
                        If myWhoField = "Produtos" Then
                           'EventosOrdemServicoPropria.txtEquipamento.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                           'EventosOrdemServicoPropria.txtEquipamento.SetFocus
                        End If
                  Case "Orcamento_Manutencao"
                         If myWhoField = "Cliente" Then
                                    Orcamento_Manutencao.txtCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                                    Orcamento_Manutencao.txtAosCuidados.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 7)
                                    Orcamento_Manutencao.txtFone.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 8)
                                    Orcamento_Manutencao.txtEmail.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 9)
                                    Orcamento_Manutencao.txtCliente.SetFocus
                         End If
                         If myWhoField = "Obra" Then Orcamento_Manutencao.txtObra.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 2): Orcamento_Manutencao.txtObra.SetFocus
                 Case "ManutencaoOSInterna"
                     If myWhoField = "OrdemServiço" Then ManutencaoOSInterna.vrtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                     If myWhoField = "Equipamento" Then
                                ManutencaoOSInterna.txtIdEquipamento.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                                ManutencaoOSInterna.txtEquipamento.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                                ManutencaoOSInterna.txtDescricao.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 2)
                                ManutencaoOSInterna.CboPatrimonio.SetFocus
                      End If
                      If myWhoField = "Servicos" Then
                                ManutencaoOSInterna.txtServico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                                ManutencaoOSInterna.txtCodigoServico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                                ManutencaoOSInterna.txtServico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 2)
                                ManutencaoOSInterna.txtQuantidadeServico.SetFocus
                      End If
                      If myWhoField = "Pecas" Then
                                ManutencaoOSInterna.txtCodigoPeca.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                                ManutencaoOSInterna.txtCodigoPeca.SetFocus
                      End If
                 Case "ManutencaoOSTerceiros"
                      If myWhoField = "OrdemServiço" Then ManutencaoOSTerceiros.vrtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                      If myWhoField = "Status" Then ManutencaoOSTerceiros.vrtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                    
                      If myWhoField = "Cliente" Then
                                ManutencaoOSTerceiros.txtIDCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                                ManutencaoOSTerceiros.txtCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                                ManutencaoOSTerceiros.cboRepresentante.SetFocus
                      End If
                      If myWhoField = "Equipamento" Then
                                ManutencaoOSTerceiros.txtEquipamento.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 2)
                                ManutencaoOSTerceiros.txtDefeitoApresentado.SetFocus
                      End If
                      If myWhoField = "Servicos" Then
                                ManutencaoOSTerceiros.txtCodigoServico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                                ManutencaoOSTerceiros.txtCodigoServico.SetFocus
                      End If
                      If myWhoField = "Pecas" Then
                                ManutencaoOSTerceiros.txtCodigoPeca.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                                ManutencaoOSTerceiros.txtCodigoPeca.SetFocus
                      End If
                 Case "ManutencaoPedidosCompra"
                      If myWhoField = "PedidoCompras" Then ManutencaoPedidosCompra.vrtCarregaPedido.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                      If myWhoField = "Fornecedor" Then
                                ManutencaoPedidosCompra.txtIDFornecedor.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                                ManutencaoPedidosCompra.txtFornecedor.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                                ManutencaoPedidosCompra.txtAprovadoPor.SetFocus
                      End If

                      If myWhoField = "Pecas" Then
                                ManutencaoPedidosCompra.txtCodigoPeca.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                                ManutencaoPedidosCompra.txtPeca.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 2)
                                ManutencaoPedidosCompra.txtCodigoPeca.SetFocus
                      End If
                 Case "Orcamento_Equipamentos"
                         If myWhoField = "Cliente" Then
                                Orcamento_Equipamentos.txtIDCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                                Orcamento_Equipamentos.txtCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                                'Orcamento_Equipamentos.txtEndereco.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 4)
                                'Orcamento_Equipamentos.txtBairro.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 5)
                                'Orcamento_Equipamentos.txtCidade.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 6)
                                'Orcamento_Equipamentos.txtAosCuidados.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 7)
                                'Orcamento_Equipamentos.txtFone.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 8)
                                'Orcamento_Equipamentos.txtEmail.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 9)
                                Orcamento_Equipamentos.txtCliente.SetFocus
                         End If
                         If myWhoField = "Obra" Then
                                Orcamento_Equipamentos.txtObra.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 2)
                                Orcamento_Equipamentos.txtObra.SetFocus
                         End If
                         If myWhoField = "Equipamentos" Then Orcamento_Equipamentos.MSHFlexGridOrcamento.TextMatrix(Orcamento_Equipamentos.MSHFlexGridOrcamento.Row, 1) = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                 Case "Orcamento_EquipamentosCompleto"
                         If myWhoField = "ID" Then Orcamento_EquipamentosCompleto.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                         If myWhoField = "Cliente" Then
                                Orcamento_EquipamentosCompleto.txtIDCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                                Orcamento_EquipamentosCompleto.txtCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                                Orcamento_EquipamentosCompleto.txtCliente.SetFocus
                         End If
                         If myWhoField = "Equipamentos" Then
                                 Orcamento_EquipamentosCompleto.MSHFlexGridOrcamento.TextMatrix(Orcamento_EquipamentosCompleto.MSHFlexGridOrcamento.Row, 0) = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                                 Orcamento_EquipamentosCompleto.MSHFlexGridOrcamento.TextMatrix(Orcamento_EquipamentosCompleto.MSHFlexGridOrcamento.Row, 1) = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                                 Orcamento_EquipamentosCompleto.MSHFlexGridOrcamento.TextMatrix(Orcamento_EquipamentosCompleto.MSHFlexGridOrcamento.Row, 2) = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 2)
                        End If
                 Case "VendasDevolucaoParcialEquipamentos"
                                If myWhoField = "Patrimonio" Then
                                     VendasDevolucaoParcialEquipamentos.txtContrato.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 2)
                                     VendasDevolucaoParcialEquipamentos.txtContrato.SetFocus
                                Else
                                     VendasDevolucaoParcialEquipamentos.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                                End If
                 Case "VendasSubstituicaoEquipamentos"
                                If myWhoField = "Patrimonio" Then
                                       VendasSubstituicaoEquipamentos.txtContrato.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 3)
                                       VendasSubstituicaoEquipamentos.txtContrato.SetFocus
                                Else
                                       VendasSubstituicaoEquipamentos.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                                End If
                 Case "FaturamentoNfe"
                        If myWhoField = "Clientes" Then FaturamentoNfe.txtCnpjCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 3): FaturamentoNfe.txtCnpjCliente.SetFocus
                        If myWhoField = "Produtos" Then FaturamentoNfe.TxtProduto.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1): FaturamentoNfe.TxtProduto.SetFocus
                        If myWhoField = "Acessorios" Then FaturamentoNfe.TxtProduto.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1): FaturamentoNfe.TxtProduto.SetFocus
                 Case "VendasOrcamentosFuros"
                         If myWhoField = "Furos" Then VendasOrcamentosFuros.MSHFlexGridOrcamento.TextMatrix(VendasOrcamentosFuros.MSHFlexGridOrcamento.Rows - 1, 2) = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                         If myWhoField = "OrcamentosFuros" Then VendasOrcamentosFuros.txtAutomatico = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                         If myWhoField = "Cliente" Then
                                VendasOrcamentosFuros.txtIDCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                               ' VendasOrcamentosFuros.txtCliente.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                               ' VendasOrcamentosFuros.txtEndereco.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 4)
                               ' VendasOrcamentosFuros.txtBairro.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 5)
                               ' VendasOrcamentosFuros.txtCidade.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 6)
                               ' VendasOrcamentosFuros.TxtContato.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 7)
                               ' VendasOrcamentosFuros.txtFone.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 8)
                                VendasOrcamentosFuros.txtCliente.SetFocus
                         End If
                         If myWhoField = "Obra" Then
                              VendasOrcamentosFuros.txtObra.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 2)
                              VendasOrcamentosFuros.txtObra.SetFocus
                         End If
                   Case "EventosRecibos"
                         If MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1) <> vbNullString Then EventosRecibos.txtNome.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 1)
                         If MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 3) <> vbNullString Then EventosRecibos.txtCPF.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 3)
                         EventosRecibos.txtNome.SetFocus
                   Case "FinanceiroControleChequesRecebidos"
                         'FinanceiroControleChequesRecebidos.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "FinanceiroFinanceiro"
                          If myWhoField = "ID" Then
                              FinanceiroFinanceiro.txtAutomaticoGrade.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                          Else
                              FinanceiroFinanceiro.comEstabelecimento.id = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                              FinanceiroFinanceiro.comEstabelecimento.SetFocus
                          End If
                          
              End Select
              SToExit
        End If
End Sub

Private Sub MSHFlexGridConsultas_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If MSHFlexGridConsultas.MouseRow <> 0 Then Exit Sub
    SortByColumn MSHFlexGridConsultas.MouseCol
End Sub
Private Sub txtDescricao_Change()
          If Len(txtDescricao) >= 2 Or FlagPesquisar Then FiltrarLctos
End Sub

Private Sub txtDescricao_GotFocus()
        With txtDescricao
                .SelLength = Len(.Text)
                .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then FiltrarLctos
End Sub

Private Sub txtDescricao_LostFocus()
         txtDescricao.BackColor = IniColorLostFocus
End Sub
