VERSION 5.00
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Tools_ImportarDados 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Importar Dados"
   ClientHeight    =   5880
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10530
   Icon            =   "AtualizaProdutos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5880
   ScaleWidth      =   10530
   Begin VB.Frame FrameProduto 
      Caption         =   "Atualização de Banco de Dados"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   4695
      Index           =   1
      Left            =   120
      TabIndex        =   15
      Top             =   1080
      Width           =   10335
      Begin VB.TextBox txtAutomatico 
         BackColor       =   &H000000C0&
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
         TabIndex        =   17
         Top             =   1320
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtIDProduto 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   5280
         Locked          =   -1  'True
         TabIndex        =   16
         Top             =   240
         Visible         =   0   'False
         Width           =   1095
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonReport 
         Height          =   1215
         Index           =   3
         Left            =   2760
         TabIndex        =   18
         ToolTipText     =   "Avançar"
         Top             =   2280
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   2143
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
         Picture         =   "AtualizaProdutos.frx":3AFA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonReport 
         Height          =   1215
         Index           =   1
         Left            =   5520
         TabIndex        =   19
         ToolTipText     =   "Sair do Lançamento."
         Top             =   2280
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   2143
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
         Picture         =   "AtualizaProdutos.frx":3CD9
         BackColor       =   14215660
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10530
      _ExtentX        =   18574
      _ExtentY        =   1720
      BackColor       =   14737632
      BorderStyle     =   1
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
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColorDescription=   4210752
      Picture         =   "AtualizaProdutos.frx":3ECD
   End
   Begin SimpleCombo.Combo Combo1 
      Height          =   315
      Left            =   1080
      TabIndex        =   1
      ToolTipText     =   "Informe a unidade de medida."
      Top             =   0
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   556
      AutoDropDown    =   -1  'True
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
   Begin VB.Label labProduto 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Unidade :"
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
      Height          =   255
      Index           =   15
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   975
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F4_Relatórios"
      Height          =   195
      Index           =   0
      Left            =   300
      TabIndex        =   13
      ToolTipText     =   "Abre as opçõe de relatórios."
      Top             =   360
      Width           =   975
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   0
      Left            =   0
      Picture         =   "AtualizaProdutos.frx":3EE9
      Top             =   360
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F5_Pesquisa"
      Height          =   195
      Index           =   1
      Left            =   1740
      TabIndex        =   12
      ToolTipText     =   "Abre a janela de pesquisa."
      Top             =   360
      Width           =   915
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   1
      Left            =   1380
      Picture         =   "AtualizaProdutos.frx":9AFB
      Stretch         =   -1  'True
      Top             =   360
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F6_Excluir"
      Height          =   195
      Index           =   2
      Left            =   3180
      TabIndex        =   11
      ToolTipText     =   "Exclui um Lançamento."
      Top             =   360
      Width           =   735
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   2
      Left            =   2820
      Picture         =   "AtualizaProdutos.frx":A93D
      Stretch         =   -1  'True
      Top             =   360
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F7_Gravar"
      Height          =   195
      Index           =   3
      Left            =   4380
      TabIndex        =   10
      ToolTipText     =   "Grava ou Altera um lançamento."
      Top             =   360
      Width           =   750
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   3
      Left            =   4020
      Picture         =   "AtualizaProdutos.frx":CA67
      Stretch         =   -1  'True
      Top             =   360
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F8_Novo"
      Height          =   195
      Index           =   4
      Left            =   5580
      TabIndex        =   9
      ToolTipText     =   "Limpa as campos para um novo lançamento."
      Top             =   360
      Width           =   660
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   4
      Left            =   5220
      Picture         =   "AtualizaProdutos.frx":CEA9
      Stretch         =   -1  'True
      Top             =   360
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Esc_Sair"
      Height          =   195
      Index           =   5
      Left            =   6660
      TabIndex        =   8
      ToolTipText     =   "Encerra a janela de lançamento."
      Top             =   360
      Width           =   630
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F4_Relatórios"
      Height          =   195
      Index           =   6
      Left            =   300
      TabIndex        =   7
      ToolTipText     =   "Abre as opçõe de relatórios."
      Top             =   360
      Width           =   975
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   5
      Left            =   0
      Picture         =   "AtualizaProdutos.frx":1313F
      Top             =   360
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F5_Pesquisa"
      Height          =   195
      Index           =   7
      Left            =   1740
      TabIndex        =   6
      ToolTipText     =   "Abre a janela de pesquisa."
      Top             =   360
      Width           =   915
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   6
      Left            =   1380
      Picture         =   "AtualizaProdutos.frx":18D51
      Stretch         =   -1  'True
      Top             =   360
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F6_Excluir"
      Height          =   195
      Index           =   8
      Left            =   3180
      TabIndex        =   5
      ToolTipText     =   "Exclui um Lançamento."
      Top             =   360
      Width           =   735
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   7
      Left            =   2820
      Picture         =   "AtualizaProdutos.frx":19B93
      Stretch         =   -1  'True
      Top             =   360
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F7_Gravar"
      Height          =   195
      Index           =   9
      Left            =   4380
      TabIndex        =   4
      ToolTipText     =   "Grava ou Altera um lançamento."
      Top             =   360
      Width           =   750
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   8
      Left            =   4020
      Picture         =   "AtualizaProdutos.frx":1BCBD
      Stretch         =   -1  'True
      Top             =   360
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F8_Novo"
      Height          =   195
      Index           =   10
      Left            =   5580
      TabIndex        =   3
      ToolTipText     =   "Limpa as campos para um novo lançamento."
      Top             =   360
      Width           =   660
   End
   Begin VB.Image ImageShotCut 
      Height          =   240
      Index           =   9
      Left            =   5220
      Picture         =   "AtualizaProdutos.frx":1C0FF
      Stretch         =   -1  'True
      Top             =   360
      Width           =   240
   End
   Begin VB.Label LabelShotCut 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Esc_Sair"
      Height          =   195
      Index           =   11
      Left            =   6660
      TabIndex        =   2
      ToolTipText     =   "Encerra a janela de lançamento."
      Top             =   360
      Width           =   630
   End
End
Attribute VB_Name = "Tools_ImportarDados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CountAll As Integer

Dim rstContratos As New ADODB.Recordset
Dim rstProdutoAlternativo As New ADODB.Recordset
Dim rstProdutoFornecedor As New ADODB.Recordset
Dim rstProdutoLista As New ADODB.Recordset

Dim SqlViewProdutos As String
Dim SqlViewProdutoAlternativo As String
Dim SqlViewProdutoFornecedor As String
Dim SqlViewProdutoLista As String
Dim SqlViewCliente, SqlView As String
Dim LiProdutoID As ListItem
Dim LiListaID As ListItem
Dim LiFornecedoresProdutoID As ListItem
Dim MovimentacaoAntigaID As ListItem
Dim CountControl As Integer
Dim axcnpj As String

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_Message "Acionando Janela de Produtos..."
                 Let VersaoWin = "V1.0.0.3 - Cadastro de Produtos"
                 S_CenterFormsSon HBSLoc, Me, 800
                 Me.Caption = VersaoWin
                 HBSLoc.Menu_Empresas.Enabled = False
            
                 With mctopbannerTela
                      .BannerCaption = "Atualiza Contratos."
                      .BannerDescription = "Cadastro."
                 End With
                 S_Windows Me, "Atualiza Datas", "Datas", True, False
                 Show
       
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            Exit Sub
            
errGoForm_Load:
        S_EndOFMessage
End Sub

Private Sub SCombos()
       
End Sub

Private Sub mcroundbuttonReport_Click(Index As Integer)
        
        Select Case Index
               Case 3:  SToSave 'ImportarFornecedores '  SToImportaClientes
               Case 1: Unload Me
        End Select
End Sub
Private Sub SToSave()

        Dim rstEntradas As New ADODB.Recordset
        Dim cmdEntradas As New ADODB.Command
        
        Dim IDProduto As Integer
        Dim FlagAll As Boolean
        Dim SqlViewCodigos As String
        Dim rstcodigos As New ADODB.Recordset
        Dim AxIDProduto As Integer
        Dim AxEntradas As Integer
        Dim AxSaidas As Integer
        Dim subcontrato As String
        Dim Contador As Integer
        Contador = 1
        S_Message "Atualizando SubContrato.."
        
       Let SqlViewProdutos = "Select * From Eventos_OrcamentosManutencao Where FlagExclusao = false"
                             
        Set rstContratos = CreateObject("ADODB.RecordSet")
        Set rstContratos.ActiveConnection = CnnConexao
             rstContratos.Open SqlViewProdutos, , adOpenKeyset, adCmdTable
        With rstContratos
            If .RecordCount > 0 Then .MoveFirst
            Do While Contador <= 11883
                       CnnConexao.Execute "insert into Eventos_OrcamentosManutencao (ID_Empresa) " & _
                                           "Values " & _
                                          "(" & EmpresaID & ")"

                    Contador = Contador + 1
            Loop
        End With
        Contador = 1
        With rstContratos
            If .RecordCount > 0 Then .MoveFirst
            Do While Contador <= 1452
                       CnnConexao.Execute "insert into Eventos_OrcamentosEquipamentos (ID_Empresa) " & _
                           " Values " & _
                           "(" & EmpresaID & ")"
     
                    Contador = Contador + 1
            Loop
        End With
        
        MsgBox "Registros Atualizados com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
        S_EndOFMessage
End Sub


Private Sub SToImportaClientes()

        
        Dim IDProduto As Integer
        Dim SqlViewCliente, SqlView As String
        Dim rstClientes As New ADODB.Recordset
        Dim rstClientesAntigos  As New ADODB.Recordset
        Dim AxIDProduto As Integer
        Dim AxEntradas As Integer
        Dim AxSaidas As Integer
        Dim subcontrato As String
        S_Message "Atualizando SubContrato.."
        Let SqlViewCliente = "Select * From Cadastro_Clientes " & _
                             "Where Cadastro_Clientes.FlagExclusao=False" & _
                             " Order By Cadastro_Clientes.Nome"
                                        
        S_Message "Abrindo o arquivo de Clientes..."
                  Set rstClientes = CreateObject("ADODB.RecordSet")
                  Set rstClientes.ActiveConnection = CnnConexao
                      rstClientes.Open SqlViewCliente, , adOpenKeyset, adCmdTable
        
        
        Let SqlViewCliente = "Select * From Cadastro_Clientes_Importados " & _
                             "Order By Cadastro_Clientes_Importados.Nome_Razao"
                                        
        S_Message "Abrindo o arquivo de Clientes..."
                  Set rstClientesAntigos = CreateObject("ADODB.RecordSet")
                  Set rstClientesAntigos.ActiveConnection = CnnConexao
                      rstClientesAntigos.Open SqlViewCliente, , adOpenKeyset, adCmdTable
       
        
        With rstClientesAntigos
            If .RecordCount > 0 Then .MoveFirst
            Do While Not .EOF
                   axcnpj = ""
                   If !Inscricao_Estadual <> "" Or !IDENTIDADE <> "" Then
                            If !Inscricao_Estadual <> "" Then
                                     If Not IsNull(!Inscricao_Estadual) Then
                                        axcnpj = !Inscricao_Estadual
                                     Else
                                        If Not IsNull(!CPF) Then axcnpj = !Inscricao_Estadual
                                     End If
                                     'axcnpj = FCNPJ(axcnpj)
                                     If axcnpj <> "" Then
                                          If Len(F_OnlyNumbers(axcnpj)) = 11 Then
                                                  If Len(axcnpj) = 11 Then axcnpj = Left(axcnpj, 3) + "." + Mid(axcnpj, 4, 3) + "." + Mid(axcnpj, 7, 3) + "-" + Right(axcnpj, 2)
                                          Else
                                                   If Len(axcnpj) = 14 Then axcnpj = Left(axcnpj, 2) + "." + Mid(axcnpj, 3, 3) + "." + Mid(axcnpj, 6, 3) + "/" + Mid(axcnpj, 9, 4) + "-" + Right(axcnpj, 2)
                                          End If
                                     End If
                            Else
                                     axcnpj = !IDENTIDADE
                            End If
                            rstClientes.AddNew
                            rstClientes!CNPJ = axcnpj
                            'rstClientes!InscricaoEstadual = !Inscricao
                            rstClientes!ID_Empresa = 1
                            rstClientes!ID_Situacao = 1
                            rstClientes!Nome = !NOME_RAZAO
                            rstClientes!Fantasia = !NOME_RAZAO
                            rstClientes!Endereco = !NUMERO_LOGRADOURO_ENDERECO_1
                            rstClientes!numero = !COMPLEMENTO_ENDERECO_1
                            'rstClientes!Complemento = !COMPLEMENTO_ENDERECO_1
                            rstClientes!Bairro = !BAIRRO_1
                            rstClientes!Cidade = !CEP_1
                            rstClientes!Estado = !PAIS_1
                            If Not IsNull(!UF_1) Then rstClientes!cep = Left(!UF_1, 5) & "-" & Right(!UF_1, 3)
                            rstClientes!Contato = !CPF_CONTATO_1
                            If !NUMERO_TELEFONE_1 = "Comercial" Or !NUMERO_TELEFONE_1 = "Fixo" Then
                               rstClientes!Telefone = !TELEFONE_PADRAO_1
                            Else
                               rstClientes!Celular = !TELEFONE_PADRAO_1
                            End If
                            If !NUMERO_TELEFONE_2 = "Comercial" Or !NUMERO_TELEFONE_2 = "Fixo" Then
                               rstClientes!Telefone = rstClientes!Telefone & " / " & !TELEFONE_PADRAO_2
                            Else
                               rstClientes!Celular = rstClientes!Celular & " / " & !TELEFONE_PADRAO_2
                            End If
                            rstClientes!DataCadastro = Left(!Credito, 10)
                            rstClientes.Update
                    End If
                   .MoveNext
              Loop
        End With
        
        MsgBox "Registros Atualizados com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
        S_EndOFMessage
End Sub

Private Sub SToImportaProdutosCilan()

        
        Dim IDProduto As Integer
       
        Dim rstProdutos As New ADODB.Recordset
        Dim rstProdutosAntigos  As New ADODB.Recordset
        S_Message "Atualizando SubContrato.."
        Let SqlViewProdutos = "Select * From Vendas_CadastroProdutos " & _
                             "Where Vendas_CadastroProdutos.FlagExclusao=False" & _
                             " Order By Vendas_CadastroProdutos.DescricaoResumida"
                                        
        S_Message "Abrindo o arquivo de Clientes..."
                  Set rstProdutos = CreateObject("ADODB.RecordSet")
                  Set rstProdutos.ActiveConnection = CnnConexao
                      rstProdutos.Open SqlViewProdutos, , adOpenKeyset, adCmdTable
        
        
        Let SqlViewProdutos = "Select * From Vendas_CadastroProdutosCilan " & _
                             "Order By Vendas_CadastroProdutosCilan.DESPRO"
                                        
        S_Message "Abrindo o arquivo de Clientes..."
                  Set rstProdutosAntigos = CreateObject("ADODB.RecordSet")
                  Set rstProdutosAntigos.ActiveConnection = CnnConexao
                      rstProdutosAntigos.Open SqlViewProdutos, , adOpenKeyset, adCmdTable
        With rstProdutosAntigos
            If .RecordCount > 0 Then .MoveFirst
            Do While Not .EOF
                    
                   rstProdutos.AddNew
                   rstProdutos!Codigo = !CodPro
                   rstProdutos!DescricaoResumida = !DESPRO
                   rstProdutos!ID_Empresa = 1
                   rstProdutos!ID_Marca = 1
                   rstProdutos!ID_Unidade = 1
                   rstProdutos!ID_LinhaDoProduto = 1
                   rstProdutos!NCM = !ClaFis
                   rstProdutos!CST = "0400"
                   rstProdutos!DataCadastro = IIf(IsNull(!datamodificou), Date, !datamodificou)
                   rstProdutos.Update
                   .MoveNext
              Loop
        End With
        
        MsgBox "Registros Atualizados com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
        S_EndOFMessage
End Sub
Private Sub ImportarFornecedores()
                   Dim rstFornecedorAtual As New ADODB.Recordset
                   Dim rstFornecedorImportar As New ADODB.Recordset
                   Dim SqlViewAtualiza As String
                   Let SqlViewAtualiza = "Select * From Cadastro_Fornecedor " & _
                                         "Where FlagExclusao = false"
                    Set rstFornecedorAtual = CreateObject("ADODB.RecordSet")
                    Set rstFornecedorAtual.ActiveConnection = CnnConexao
                        rstFornecedorAtual.Open SqlViewAtualiza, , adOpenKeyset, adCmdTable
                        
                        
                     Let SqlViewAtualiza = "Select * From Cadastro_FornecedoresCollete " & _
                                           "order by Nome_Razao"
                    Set rstFornecedorImportar = CreateObject("ADODB.RecordSet")
                    Set rstFornecedorImportar.ActiveConnection = CnnConexao
                        rstFornecedorImportar.Open SqlViewAtualiza, , adOpenKeyset, adCmdTable
                        
                    With rstFornecedorImportar
                        If .RecordCount > 0 Then .MoveFirst
                        Do While Not .EOF
                           rstFornecedorAtual.AddNew
                           rstFornecedorAtual!CNPJ = IIf(IsNull(!CNPJ), Null, !CNPJ)
                           rstFornecedorAtual!InscricaoEstadual = IIf(IsNull(!Inscricao_Estadual), Null, !Inscricao_Estadual)
                           rstFornecedorAtual!Nome = !NOME_RAZAO
                           rstFornecedorAtual!Fantasia = IIf(IsNull(!NOME_FANTASIA), Null, !NOME_FANTASIA)
                           rstFornecedorAtual!cep = IIf(IsNull(!CEP_1), Null, !CEP_1)
                           rstFornecedorAtual!Endereco = IIf(IsNull(!Logradouro_1), Null, !Logradouro_1)
                           rstFornecedorAtual!numero = IIf(IsNull(!NUMERO_LOGRADOURO_ENDERECO_1), Null, !NUMERO_LOGRADOURO_ENDERECO_1)
                           If Not IsNull(!COMPLEMENTO_ENDERECO_1) Then rstFornecedorAtual!Complemento = IIf(IsNull(!COMPLEMENTO_ENDERECO_1), Null, !COMPLEMENTO_ENDERECO_1)
                           rstFornecedorAtual!Bairro = IIf(IsNull(!BAIRRO_1), Null, !BAIRRO_1)
                           rstFornecedorAtual!Cidade = IIf(IsNull(!CIDADE_1), Null, !CIDADE_1)
                           rstFornecedorAtual!Estado = IIf(IsNull(!UF_1), Null, !UF_1)
                           rstFornecedorAtual!Telefone1 = IIf(IsNull(!NUMERO_TELEFONE_1), Null, !NUMERO_TELEFONE_1)
                           rstFornecedorAtual!email = IIf(IsNull(!CONTATO_INTERNET_1), Null, !CONTATO_INTERNET_1)
                           rstFornecedorAtual!DataCadastro = IIf(IsNull(!DATA_CADASTRO), Null, !DATA_CADASTRO)
                           .MoveNext
                        Loop
                    End With
End Sub
Private Function FCNPJ(axcnpj As String) As String
       If Len(F_OnlyNumbers(axcnpj)) = 11 Then
              If Len(axcnpj) = 11 Then axcnpj = Left(axcnpj, 3) + "." + Mid(axcnpj, 4, 3) + "." + Mid(axcnpj, 7, 3) + "-" + Right(axcnpj, 2)
       Else
               If Len(axcnpj) = 14 Then axcnpj = Left(axcnpj, 2) + "." + Mid(axcnpj, 3, 3) + "." + Mid(axcnpj, 6, 3) + "/" + Mid(axcnpj, 9, 4) + "-" + Right(axcnpj, 2)
       End If
       FCNPJ axcnpj
End Function
