VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{F4D98A18-8274-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mcpbarv2.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form ToolsSensitiveSearch 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Sistema de Pesquisa. "
   ClientHeight    =   7125
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11775
   Icon            =   "Tools_SensitiveSearch.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7125
   ScaleWidth      =   11775
   Begin mccommandv102.mcroundbutton mcroundbuttonPesquisa 
      Height          =   555
      Index           =   1
      Left            =   8040
      TabIndex        =   6
      ToolTipText     =   "Sistema de pesquisa avançada..."
      Top             =   6360
      Visible         =   0   'False
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   979
      Caption         =   "&Avançado >>"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonPesquisa 
      Height          =   555
      Index           =   0
      Left            =   9840
      TabIndex        =   5
      ToolTipText     =   "Sair do Sistema de Pesquisa..."
      Top             =   6360
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   979
      Caption         =   "&Sair..."
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   14215660
   End
   Begin prjmcpbar.mcpbar mcpbarPesquisa 
      Height          =   255
      Left            =   120
      Top             =   6735
      Width           =   6135
      _ExtentX        =   10821
      _ExtentY        =   450
      BarColor2       =   12632064
      Caption         =   "Carregando..."
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Value           =   1
   End
   Begin VB.TextBox txtBusca 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      MaxLength       =   50
      TabIndex        =   4
      Text            =   "Digite aqui o que deseja pesquisar..."
      ToolTipText     =   "Ao digitar o Sistema de Pesquisa vai localizando a que satisfaz a condição."
      Top             =   6420
      Width           =   6135
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   1614
      BackColor       =   14737632
      BorderStyle     =   1
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontDescription {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColorDescription=   4210752
      Picture         =   "Tools_SensitiveSearch.frx":08CA
   End
   Begin VB.Frame fraPesquisa 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808000&
      Height          =   5175
      Index           =   0
      Left            =   0
      TabIndex        =   1
      Top             =   960
      Width           =   11775
      Begin VB.ComboBox ComboCampos 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   7
         ToolTipText     =   "Escolha o campo que deseja."
         Top             =   480
         Width           =   5055
      End
      Begin MSComctlLib.ListView ListViewPesquisa 
         Height          =   4215
         Left            =   120
         TabIndex        =   0
         Top             =   840
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   7435
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   16777215
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin VB.Label LabelToolsSensitiveSearch 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Qual campo ?"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   990
      End
   End
End
Attribute VB_Name = "ToolsSensitiveSearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rstSensitiveSearch As New ADODB.Recordset
Dim SqlViewSensitiveSearch As String
Dim CountControl As Integer
Dim VersaoWin As String

Dim NameTable As String
Dim ParametrosInformados As Variant
Dim arrayFields As Variant
Dim arrayTitule As Variant
Dim arrayRelationShip As Variant
Dim TypeInformation As String
Dim ListItensPesquisaID As ListItem

Private myWhoParameters As Variant
Private myWhoForm As Variant
Private myWhoField As Variant
Private myWhoRelationShip As Variant
Private myWhoSql As Variant

'Public Property Get PassVarWhoParameters() As Variant
'        PassVarWhoParameters = myWhoParameters
'End Property

Public Property Let PassVarWhoParameters(ByVal vNewValue As Variant)
         myWhoParameters = vNewValue
End Property

'Public Property Get PassVarWhoForm() As Variant
'        PassVarWhoForm = myWhoForm
'End Property

Public Property Let PassVarWhoForm(ByVal vNewValue As Variant)
         myWhoForm = vNewValue
End Property

'Public Property Get PassVarWhoField() As Variant
'        PassVarWhoField = myWhoField
'End Property

Public Property Let PassVarWhoField(ByVal vNewValue As Variant)
         myWhoField = vNewValue
End Property

Public Property Let PassVarWhoRelationShip(ByVal vNewValue As Variant)
         myWhoRelationShip = vNewValue
End Property

Public Property Let PassVarWhoSql(ByVal vNewValue As Variant)
         myWhoSql = vNewValue
End Property

Private Sub SEscolhido(argID As Integer)
        On Error GoTo errorEscolhido

        If argID = 0 Then Exit Sub
        
        With rstSensitiveSearch
             If .RecordCount > 0 Then .MoveFirst
             .Find arrayFields(0) & "=" & argID
        End With
        
        Select Case myWhoForm
               Case "CadastroBancos"
                             CadastroBancos.txtAutomatico.Text = IIf(IsNull(rstSensitiveSearch.Fields(0)), vbNullString, rstSensitiveSearch.Fields(0))
               Case "Cadastro_Fornecedor"
                       Select Case myWhoField
                           Case "ID"
                                Cadastro_Fornecedor.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                           Case "txtEstado"
                                Cadastro_Fornecedor.txtEstado.Text = rstSensitiveSearch.Fields(1)
                           Case "txtCidade"
                                Cadastro_Fornecedor.txtCidade.Text = rstSensitiveSearch.Fields(1)
                       End Select
                Case "CadastroTelemarketing"
                             Movimento_CadastroTelemarketing.txtAutomatico.Text = IIf(IsNull(rstSensitiveSearch.Fields(0)), vbNullString, rstSensitiveSearch.Fields(0))
             
              
               Case "VendasObra"
                    Select Case myWhoField
                           Case "ID"
                                VendasObra.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                    End Select
              
               Case "VendasClientes"
                    Select Case myWhoField
                           Case "ID"
                                VendasClientes.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                           Case "txtNome"
                                VendasClientes.txtNome.Text = rstSensitiveSearch.Fields(2)
                           Case "MasCep"
                                VendasClientes.MasCep.Text = rstSensitiveSearch.Fields(1)
                           Case "txtBairro"
                                VendasClientes.txtBairro.Text = rstSensitiveSearch.Fields(1)
                           Case "txtCidade"
                                VendasClientes.txtCidade.Text = rstSensitiveSearch.Fields(1)
                           Case "txtEstado"
                                VendasClientes.txtEstado.Text = rstSensitiveSearch.Fields(1)
                           Case "MasCepCobranca"
                                VendasClientes.masCepCobranca.Text = rstSensitiveSearch.Fields(1)
                           Case "txtBairroCobranca"
                                VendasClientes.txtBairroCobranca.Text = rstSensitiveSearch.Fields(1)
                           Case "txtCidadeCobranca"
                                VendasClientes.txtCidadeCobranca.Text = rstSensitiveSearch.Fields(1)
                           Case "txtEstadoCobranca"
                                VendasClientes.txtEstadoCobranca.Text = rstSensitiveSearch.Fields(1)
                           Case "comRepresentante"
                                VendasClientes.comRepresentante.ID = rstSensitiveSearch.Fields(0)
                    End Select
               Case "TabelasGenericas"
                    Select Case myWhoField
                           Case "ID"
                                TabelasGenericas.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                    End Select
               Case "VendasTabelaLinhaDoProduto"
                    Select Case myWhoField
                           Case "ID"
                                TabelasGenericas.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                    End Select
               Case "VendasTabelaBloqueio"
                    Select Case myWhoField
                           Case "ID"
                                TabelasGenericas.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                    End Select
               Case "VendasTabelaRegimeTributario"
                    Select Case myWhoField
                           Case "ID"
                                TabelasGenericas.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                    End Select
               Case "VendasTabelaSituacaoCliente"
                    Select Case myWhoField
                           Case "ID"
                                TabelasGenericas.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                    End Select
               Case "VendasTabelaSituacaoOrcamento"
                    Select Case myWhoField
                           Case "ID"
                                TabelasGenericas.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                    End Select
               Case "VendasTabelaTipoDeFrete"
                    Select Case myWhoField
                           Case "ID"
                                TabelasGenericas.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                    End Select
               Case "VendasTabelaTipoDeIcms"
                    Select Case myWhoField
                           Case "ID"
                                TabelasGenericas.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                    End Select
               Case "VendasTabelaTipoDeIPI"
                    Select Case myWhoField
                           Case "ID"
                                TabelasGenericas.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                    End Select
               Case "VendasTabelaTipoDeTransporte"
                    Select Case myWhoField
                           Case "ID"
                                TabelasGenericas.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                    End Select
               Case "VendasTransportadora"
                                VendasTransportadora.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
               Case "VendasRepresentante"
                    Select Case myWhoField
                           Case "ID"
                                VendasRepresentante.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                           Case "txtNome"
                                VendasRepresentante.txtNome.Text = rstSensitiveSearch.Fields(2)
                           Case "MasCep"
                                VendasRepresentante.MasCep.Text = rstSensitiveSearch.Fields(1)
                           Case "txtBairro"
                                VendasRepresentante.txtBairro.Text = rstSensitiveSearch.Fields(1)
                           Case "txtCidade"
                                VendasRepresentante.txtCidade.Text = rstSensitiveSearch.Fields(1)
                           Case "txtEstado"
                                VendasRepresentante.txtEstado.Text = rstSensitiveSearch.Fields(1)
                    End Select
               Case "Empresas"
                    Select Case myWhoField
                           Case "ID"
                                VendasClientes.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                           Case "txtNome"
                                VendasClientes.txtNome.Text = rstSensitiveSearch.Fields(2)
                           Case "MasCep"
                                VendasClientes.MasCep.Text = rstSensitiveSearch.Fields(1)
                           Case "txtBairro"
                                VendasClientes.txtBairro.Text = rstSensitiveSearch.Fields(1)
                           Case "txtCidade"
                                VendasClientes.txtCidade.Text = rstSensitiveSearch.Fields(1)
                           Case "txtEstado"
                                VendasClientes.txtEstado.Text = rstSensitiveSearch.Fields(1)
                    End Select
               Case "VendasProdutos"
                     Select Case myWhoField
                            Case "txtAutomatico"
                                 VendasProdutos.txtAutomatico = rstSensitiveSearch.Fields(0)
                            Case "comUnidade"
                                 VendasProdutos.comUnidade.ID = rstSensitiveSearch.Fields(0)
                            Case "comboTipoDeProduto"
                                 VendasProdutos.comboTipoDeProduto.ID = rstSensitiveSearch.Fields(0)
                            Case "ComboLinhaDoProduto"
                                 VendasProdutos.ComboLinhaDoProduto.ID = rstSensitiveSearch.Fields(0)
                            Case "Acessorios"
                                 VendasProdutos.MSHFlexGridAcessorios.TextMatrix(VendasProdutos.MSHFlexGridAcessorios.Rows - 1, 1) = rstSensitiveSearch.Fields(1)
                     End Select
                Case "VendasAcessoriosProdutos"
                       VendasAcessoriosProdutos.txtAutomatico = rstSensitiveSearch.Fields(0)
               
               Case "FinanceiroFinanceiro"
                             FinanceiroFinanceiro.txtAutomaticoGrade.Text = IIf(IsNull(rstSensitiveSearch.Fields(0)), vbNullString, rstSensitiveSearch.Fields(0))
               Case "FinanceiroControleCheques"
                             FinanceiroControleCheques.txtAutomatico.Text = IIf(IsNull(rstSensitiveSearch.Fields(0)), vbNullString, rstSensitiveSearch.Fields(0))
               Case "VendasOrcamentos"
                    Select Case myWhoField
                           Case "ID"
                                VendasOrcamentos.txtAutomatico.Text = rstSensitiveSearch.Fields(0)
                           Case "Equipamento"
                                With VendasOrcamentos.MSHFlexGridOrcamento
                                     .Col = 1: .Row = .Rows - 1
                                     .Text = rstSensitiveSearch.Fields(1)
                                End With
                           Case "Acessorio"
                                With VendasOrcamentos.MSHFlexGridAcessorios
                                     .Col = 1: .Row = .Rows - 1
                                     .Text = rstSensitiveSearch.Fields(1)
                                End With
                           Case "comboCliente"
                                VendasOrcamentos.comboCliente.ID = rstSensitiveSearch.Fields(0)
                           Case "comboObra"
                                VendasOrcamentos.comboObra.ID = rstSensitiveSearch.Fields(0)
                    End Select
               Case "Orcamento_Equipamentos"
                     Select Case myWhoField
                             Case "txtAutomatico"
                                  Orcamento_Equipamentos.txtAutomatico.Text = IIf(IsNull(rstSensitiveSearch.Fields(0)), vbNullString, rstSensitiveSearch.Fields(0))
                             Case "Cliente"
                                  Orcamento_Equipamentos.txtIDCliente.Text = IIf(IsNull(rstSensitiveSearch.Fields(0)), vbNullString, rstSensitiveSearch.Fields(0))
                                  Orcamento_Equipamentos.txtCliente.Text = IIf(IsNull(rstSensitiveSearch.Fields(3)), vbNullString, rstSensitiveSearch.Fields(3))
                                  Orcamento_Equipamentos.txtCliente.SetFocus
                             Case "Obra"
                                  Orcamento_Equipamentos.txtObra.Text = IIf(IsNull(rstSensitiveSearch.Fields(1)), vbNullString, rstSensitiveSearch.Fields(1))
                                  Orcamento_Equipamentos.txtObra.SetFocus
                     End Select
                 Case "Orcamento_Manutencao"
                     Select Case myWhoField
                             Case "txtAutomatico"
                                  Orcamento_Manutencao.txtAutomatico.Text = IIf(IsNull(rstSensitiveSearch.Fields(0)), vbNullString, rstSensitiveSearch.Fields(0))
                             Case "Cliente"
                                  Orcamento_Manutencao.txtCliente.Text = IIf(IsNull(rstSensitiveSearch.Fields(2)), vbNullString, rstSensitiveSearch.Fields(2))
                                  Orcamento_Manutencao.txtCliente.SetFocus
                             Case "Obra"
                                  Orcamento_Manutencao.txtObra.Text = IIf(IsNull(rstSensitiveSearch.Fields(1)), vbNullString, rstSensitiveSearch.Fields(1))
                                  Orcamento_Manutencao.txtObra.SetFocus
                     End Select
                 Case "VendasOrcamentosFuros"
                     Select Case myWhoField
                             Case "txtAutomatico"
                                  VendasOrcamentosFuros.txtAutomatico.Text = IIf(IsNull(rstSensitiveSearch.Fields(0)), vbNullString, rstSensitiveSearch.Fields(0))
                             Case "Cliente"
                                  VendasOrcamentosFuros.txtIDCliente.Text = IIf(IsNull(rstSensitiveSearch.Fields(0)), vbNullString, rstSensitiveSearch.Fields(0))
                                  VendasOrcamentosFuros.txtCliente.Text = IIf(IsNull(rstSensitiveSearch.Fields(2)), vbNullString, rstSensitiveSearch.Fields(2))
                                  VendasOrcamentosFuros.txtCliente.SetFocus
                             Case "Obra"
                                  VendasOrcamentosFuros.txtObra.Text = IIf(IsNull(rstSensitiveSearch.Fields(1)), vbNullString, rstSensitiveSearch.Fields(1))
                                  VendasOrcamentosFuros.txtObra.SetFocus
                             Case "Furos"
                                 VendasOrcamentosFuros.MSHFlexGridOrcamento.TextMatrix(VendasOrcamentosFuros.MSHFlexGridOrcamento.Rows - 1, 2) = rstSensitiveSearch.Fields(1)
                     End Select
                     
               Case "VendasDevolucaoParcialEquipamentos"
                                  VendasDevolucaoParcialEquipamentos.txtAutomatico.Text = IIf(IsNull(rstSensitiveSearch.Fields(0)), vbNullString, rstSensitiveSearch.Fields(0))
        End Select
        
        SToExit
        
errorEscolhido:
       S_EndOFMessage
End Sub

Private Sub SLoadGrid()
    On Error GoTo ErrorSload
       
        Dim TextoDaCombo As String
        With rstSensitiveSearch
             If .RecordCount = 0 Then
                ListViewPesquisa.ListItems.Clear
                Exit Sub
             End If
             
             'Titulos
             With mctopbannerTela
                  .BannerCaption = "Arquivo: " & NameTable
                  .BannerDescription = "Registros Atuais: " & F_Zero(CStr(rstSensitiveSearch.RecordCount), 5)
             End With
             
             'Adicionar os campos na combo e carregando os titulos da grade
             Dim CountAllFields As Integer
             ListViewPesquisa.ColumnHeaders.Clear
             ListViewPesquisa.ListItems.Clear
             
             TextoDaCombo = ComboCampos.Text
             ComboCampos.Clear
             For CountAllFields = 0 To .Fields.Count - 1
                 'Criando cabeçalho da tabela
                 If CountAllFields = 0 Then
                    ListViewPesquisa.ColumnHeaders.Add , , "ID", 0
                 Else
                    ComboCampos.AddItem .Fields(CountAllFields).Name
                    ComboCampos.ItemData(ComboCampos.NewIndex) = .Fields(CountAllFields).Type
                    If Len(arrayFields(CountAllFields)) > .Fields(CountAllFields).DefinedSize Then
                       ListViewPesquisa.ColumnHeaders.Add , , arrayTitule(CountAllFields), IIf((Len(arrayTitule(CountAllFields)) * 120) < 1000, 1000, Len(arrayTitule(CountAllFields)) * 120)
                    Else
                       ListViewPesquisa.ColumnHeaders.Add , , arrayTitule(CountAllFields), IIf((.Fields(CountAllFields).DefinedSize * 120) < 1000, 1000, .Fields(CountAllFields).DefinedSize * 120)
                    End If
                 End If
             Next
             If TextoDaCombo <> vbNullString Then ComboCampos.Text = TextoDaCombo
   
             'Carregar a grade
             Dim CountItens As Integer
             Dim CountProgressBar As Long
             mcpbarPesquisa.Max = .RecordCount
             mcpbarPesquisa.Min = 1
             mcpbarPesquisa.Visible = True
             Do While Not .EOF
                      Set ListItensPesquisaID = ListViewPesquisa.ListItems.Add(, "ID" & Str(.Fields(0)), .Fields(0))
                      For CountItens = 1 To .Fields.Count - 1
                          ListItensPesquisaID.SubItems(CountItens) = IIf(IsNull(.Fields(CountItens)), vbNullString, .Fields(CountItens))
                      Next
                      
                      CountProgressBar = CountProgressBar + 1
                      mcpbarPesquisa.Value = CountProgressBar
                      .MoveNext
             Loop
             mcpbarPesquisa.Visible = False
             ListViewPesquisa.SortKey = CDbl(ParametrosInformados(3))
             If ComboCampos.Text = vbNullString Then
                 ComboCampos.Text = .Fields(.Fields.Count - 1).Name
             End If
        End With
        
ErrorSload:
End Sub

Private Sub SRunFilter(argString As String)
        'If argString = vbNullString Then
           'FOqueProcurar = False
           'Exit Sub
        'End If
        
        Rem *** Analisando faixa de pesquisa ***
        Dim CountLetter As Integer
        Dim CountArray As Integer
        Dim SumLetter As String
        Dim SentencaSql As String
        Dim arraySentencas As Variant
        
        'Qual o tipo da informação
        Select Case F_FieldType(ComboCampos.ItemData(ComboCampos.ListIndex))
               Case "(DBTYPE_STRING)": Let TypeInformation = "'"
               Case "(DBTYPE_NUMERIC)": Let TypeInformation = ""
               Case "(DBTYPE_DBDATE)": Let TypeInformation = "#"
               Case Else
                    Let TypeInformation = ""
        End Select
        
               
        arraySentencas = Split(argString, ";")
        For CountArray = 0 To UBound(arraySentencas)
            Let SumLetter = SumLetter & "("
            If InStrRev(arraySentencas(CountArray), "-") > 0 Then
               Let SumLetter = SumLetter & NameTable & "." & ComboCampos.Text & ">=" & TypeInformation & arraySentencas(CountArray)
               Let SumLetter = Replace(SumLetter, "-", "' and " & NameTable & "." & ComboCampos.Text & "<=" & TypeInformation)
               Let SumLetter = SumLetter & TypeInformation
            End If
            Let SumLetter = SumLetter & ") or "
        Next
        
        'Monta sentença sql
       'Select Case ComboCondicoesDePesquisa.Text
       '        Case "Contenha": Let SentencaSql = NameTable & "." & ComboCampos.Text & "Like " & TypeInformation & "%" & ComboOQueProcurar.Text & "%" & TypeInformation
       '        Case "Igual": Let SentencaSql = NameTable & "." & ComboCampos.Text & "=" & TypeInformation & ComboOQueProcurar.Text & "%" & TypeInformation
       '        Case "Somente no Inicio": Let SentencaSql = NameTable & "." & ComboCampos.Text & "Like " & TypeInformation & "%" & ComboOQueProcurar.Text & TypeInformation
       '        Case "Diferente deste": Let SentencaSql = NameTable & "." & ComboCampos.Text & "Like " & TypeInformation & "%" & ComboOQueProcurar.Text & "%" & TypeInformation
       ' End Select
        
        
        'Executa a senteça sql
        Let SqlViewSensitiveSearch = "Select "
        For CountArray = 1 To ComboCampos.ListCount - 1
            SqlViewSensitiveSearch = SqlViewSensitiveSearch & NameTable & "." & ComboCampos.ListIndex = CountArray & ", "
        Next
        Let SqlViewSensitiveSearch = Left$(SqlViewSensitiveSearch, Len(SqlViewSensitiveSearch) - 2)
        Let SqlViewSensitiveSearch = SqlViewSensitiveSearch & " From " & NameTable & " Where " & SentencaSql
        rstSensitiveSearch.Open SqlViewSensitiveSearch, , adOpenForwardOnly, adLockReadOnly
        SLoadGrid
        Rem ************************************
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SAnalisando()
        Dim SentencaSql As String
        Dim SentencaRelationShip As String
      '  On Error GoTo GoSAnalisando
        '0 - Tabela
        '1 - Campos da tabela
        '2 - Títulos dos campos
        '3 - Campo padrão de pesquisa a setar
        '4 - Condição padrão de busca
        
        If myWhoParameters = vbNullString Then
           'avançando
        Else
            ParametrosInformados = Split(myWhoParameters, "|")
            Let NameTable = ParametrosInformados(0)
            Let arrayFields = Split(ParametrosInformados(1), "/")
            Let arrayTitule = Split(ParametrosInformados(2), "/")
            Let arrayRelationShip = Split(myWhoRelationShip, "/")
            
            'Montar os campos que deseja abrir
            Dim CountForFields As Integer

            If myWhoSql <> vbNullString Then
               Let SentencaSql = myWhoSql
            Else
                Dim CountRelationShip As Integer
                Let SentencaSql = "Select "
                For CountForFields = 0 To UBound(arrayFields)
                    Let SentencaSql = SentencaSql
                    If InStrRev(arrayFields(CountForFields), ".") > 0 Then
                       Let SentencaSql = SentencaSql & arrayFields(CountForFields)
                       
                       'Construindo relacionamentos
                       Let SentencaRelationShip = SentencaRelationShip & _
                           " LEFT JOIN " & Left(arrayRelationShip(CountRelationShip), InStrRev(arrayRelationShip(CountRelationShip), ".") - 1) & " ON " & _
                           NameTable & "." & Right(arrayRelationShip(CountRelationShip), Len(arrayRelationShip(CountRelationShip)) - InStrRev(arrayRelationShip(CountRelationShip), ".")) & _
                           "=" & arrayRelationShip(CountRelationShip)
                       Let CountRelationShip = CountRelationShip + 1
                    Else
                       Let SentencaSql = SentencaSql & NameTable & "." & arrayFields(CountForFields) & _
                                                                   " AS " & arrayTitule(CountForFields)
                                    
                    End If
                    Let SentencaSql = SentencaSql & ", "
                Next
                If Left$(NameTable, 6) = "System" Or Left$(NameTable, 6) = "Tabela" Then
                    Let SentencaSql = Trim(Left$(SentencaSql, Len(SentencaSql) - 2)) & _
                                     " From " & NameTable & " " & IIf(Trim(SentencaRelationShip) = vbNullString, vbNullString, SentencaRelationShip) & _
                                     " Where ((" & NameTable & ".FlagExclusao)=False) " & _
                                     " Order By " & NameTable & "." & arrayFields(ParametrosInformados(3))
                Else
                    Let SentencaSql = Trim(Left$(SentencaSql, Len(SentencaSql) - 2)) & _
                                     " From " & NameTable & " " & IIf(Trim(SentencaRelationShip) = vbNullString, vbNullString, SentencaRelationShip) & _
                                     " Where (((" & NameTable & ".ID_Empresa)=" & EmpresaID & ") and ((" & NameTable & ".FlagExclusao)=False)) " & _
                                     " Order By " & NameTable & "." & arrayFields(ParametrosInformados(3))
                End If
                If Not F_ResearchTables(NameTable) Then Exit Sub
            End If
            
            Set rstSensitiveSearch = CreateObject("ADODB.Recordset")
            Set rstSensitiveSearch.ActiveConnection = CnnConexao
            rstSensitiveSearch.Open SentencaSql, , adOpenForwardOnly, adLockReadOnly

            SLoadGrid
            txtBusca.SetFocus
        End If
        
        Exit Sub
        
GoSAnalisando:
End Sub

Private Sub ComboCampos_GotFocus()
        With ComboCampos
             '.SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ComboCampos_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBusca.SetFocus
End Sub

Private Sub ComboCampos_LostFocus()
        ComboCampos.BackColor = IniColorLostFocus
End Sub


Private Sub CommandEmail_Click(Index As Integer)
End Sub



Private Sub CommandPesquisa_Click(Index As Integer)
        Select Case Index
               Case 0
               Case 1: SToExit
               Case 2: SRunFilter ComboCampos.Text
        End Select
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
'                  Case vbKeyF3: SToKeyPress
'                  Case vbKeyF4: SToReport
'                  Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch
'                  Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
'                  Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
'                  Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew
'                  Case vbKeyHome: If Shift = 1 Then SToNextRegister
'                  Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
'                  Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
'                  Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
                  Case vbKeyEscape: SToExit
                  Case vbKeyControl
                       Let CountControl = CountControl + 1
                       Select Case CountControl
                              Case 0: txtBusca.SetFocus
                              Case 1: ListViewPesquisa.SetFocus
                              Case Else
                                   Let CountControl = 0
                                   txtBusca.SetFocus
                        End Select
           End Select
        End If
End Sub

Private Sub Form_Load()
        On Error GoTo GoF_ResearchTables
        
        Let VersaoWin = "V1.0.0.1 - Sistema de Pesquisa"
        S_Message "Acionando Procura sensível..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Procura Sensível.", "Procure a informação que desejar utilizando esta pesquisa.", False, False
                  Show
                  Me.Top = 100
                  SAnalisando
                            
          S_EndOFMessage
          Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            SToExit
            Exit Sub
        
errConfiguracoes:
          Resume Next
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstSensitiveSearch.Close
End Sub

Private Sub ListViewPesquisa_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewPesquisa, ColumnHeader.Index - 1
End Sub

Private Sub ListViewPesquisa_DblClick()
        If rstSensitiveSearch.RecordCount > 0 Then
           SEscolhido Trim(Mid$((ListViewPesquisa.SelectedItem.Key), 4, Len(ListViewPesquisa.SelectedItem.Key) - 3))
        End If
End Sub

Private Sub ListViewPesquisa_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             SEscolhido Trim(Mid$((ListViewPesquisa.SelectedItem.Key), 4, Len(ListViewPesquisa.SelectedItem.Key) - 3))
          End If
End Sub

Private Sub mcroundbuttonPesquisa_Click(Index As Integer)
        Select Case Index
               Case 0: SToExit
               Case 1
                   ' ToolsSensitiveSearchAdvanced.Show
        End Select
End Sub

Private Sub txtBusca_Change()
        If Trim(ComboCampos.Text) = vbNullString Then
           S_ErroBox "Não foi informado o campo de pesquisa...", _
                     "Escolha o campo que deseja iniciar as pesquisas.", _
                     "Validação de Campo - Combo de Campos."
           ComboCampos.SetFocus
           Exit Sub
        End If
        
        'Qual o tipo da informação
        Select Case F_FieldType(ComboCampos.ItemData(ComboCampos.ListIndex))
               Case "(DBTYPE_STRING)": Let TypeInformation = "'"
               Case "(DBTYPE_NUMERIC)": Let TypeInformation = ""
               Case "(DBTYPE_DBDATE)": Let TypeInformation = "#"
               Case Else
                    Let TypeInformation = ""
        End Select
        
        If txtBusca.Text <> vbNullString Then
           Set rstSensitiveSearch = F_FilterFieldsRST(rstSensitiveSearch, ComboCampos.Text & " Like " & TypeInformation & txtBusca.Text & "%" & TypeInformation)
        Else
           rstSensitiveSearch.Filter = adFilterNone
        End If
        SLoadGrid
End Sub

Private Sub txtBusca_GotFocus()
        With txtBusca
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtBusca_LostFocus()
        txtBusca.BackColor = IniColorLostFocus
End Sub
