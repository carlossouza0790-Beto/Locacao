VERSION 5.00
Begin VB.Form ToolsTransferencias 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Transferencia de dados"
   ClientHeight    =   3675
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6750
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3675
   ScaleWidth      =   6750
   Begin VB.TextBox txtEmail 
      Height          =   285
      Left            =   1560
      TabIndex        =   12
      Top             =   1680
      Width           =   1455
   End
   Begin VB.TextBox txtContato 
      Height          =   285
      Left            =   1560
      TabIndex        =   10
      Top             =   1200
      Width           =   1455
   End
   Begin VB.CommandButton CommandButton 
      Caption         =   "Sair"
      Height          =   495
      Index           =   1
      Left            =   5280
      TabIndex        =   9
      Top             =   3120
      Width           =   1335
   End
   Begin VB.CommandButton CommandButton 
      Caption         =   "Transferir"
      Height          =   495
      Index           =   0
      Left            =   3840
      TabIndex        =   8
      Top             =   3120
      Width           =   1335
   End
   Begin VB.OptionButton OptionTable 
      Caption         =   "Cadastro de Produtos"
      Height          =   195
      Index           =   3
      Left            =   3480
      TabIndex        =   7
      Top             =   2760
      Width           =   3135
   End
   Begin VB.OptionButton OptionTable 
      Caption         =   "Cadastro de Cliente"
      Height          =   195
      Index           =   2
      Left            =   3480
      TabIndex        =   6
      Top             =   2400
      Width           =   3135
   End
   Begin VB.OptionButton OptionTable 
      Caption         =   "Cadastro de Transportadora"
      Height          =   195
      Index           =   1
      Left            =   3480
      TabIndex        =   5
      Top             =   2040
      Width           =   3135
   End
   Begin VB.OptionButton OptionTable 
      Caption         =   "Cadastro de Representante"
      Height          =   195
      Index           =   0
      Left            =   3480
      TabIndex        =   4
      Top             =   1680
      Width           =   3135
   End
   Begin VB.TextBox txtPara 
      Height          =   285
      Left            =   1560
      TabIndex        =   3
      Top             =   720
      Width           =   5055
   End
   Begin VB.TextBox txtTransferenciaDe 
      Height          =   285
      Left            =   1560
      TabIndex        =   0
      Top             =   240
      Width           =   5055
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Email:"
      Height          =   195
      Index           =   3
      Left            =   1020
      TabIndex        =   13
      Top             =   1680
      Width           =   420
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Contato:"
      Height          =   195
      Index           =   2
      Left            =   840
      TabIndex        =   11
      Top             =   1200
      Width           =   600
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Para:"
      Height          =   195
      Index           =   1
      Left            =   1080
      TabIndex        =   2
      Top             =   720
      Width           =   375
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Transferendo de:"
      Height          =   195
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "ToolsTransferencias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub SToTransfer()
        Dim Telefone1 As String
        Dim Telefone2 As String
        Dim Telefone3 As String
        Dim Telefone4 As String
        Dim Celular As String
        Dim Contato As String
        Dim Fax As String
        Dim Email As String
        Dim Homepage As String
        Dim ID As Integer

        Dim rstAntiga As New ADODB.Recordset
        Dim rstVendas As New ADODB.Recordset
        Dim rstContatos As New ADODB.Recordset
        Dim rstEmail As New ADODB.Recordset

        Dim CountFor As Integer
        
        If OptionTable(0).Value Then
           rstAntiga.Open "Select * From Cadastro_Representante", , adOpenForwardOnly, adLockReadOnly
           rstVendas.Open "Select * From Vendas_CadastroRepresentante", , adOpenKeyset, adLockOptimistic
           rstContatos.Open "Select * From Vendas_CadastroRepresentanteContatos", , adOpenKeyset, adLockOptimistic
           
           With rstAntiga
                Do While Not .EOF
                        txtTransferenciaDe.Text = !Nome
                        txtTransferenciaDe.Refresh
                        rstVendas.AddNew
                        rstVendas!ID_Empresa = EmpresaID
                        If Not IsNull(!Codigo) Then rstVendas!Codigo = !Codigo
                        If Not IsNull(!Cnpj) Then rstVendas!Cnpj = !Cnpj
                        If Not IsNull(!InscricaoEstadual) Then rstVendas!InscricaoEstadual = !InscricaoEstadual
                        If Not IsNull(!Nome) Then rstVendas!Nome = !Nome
                        If Not IsNull(!Apelido) Then rstVendas!Apelido = !Apelido
                        If Not IsNull(!CEP) Then rstVendas!CEP = !CEP
                        If Not IsNull(!Endereco) Then rstVendas!Endereco = !Endereco
                        If Not IsNull(!numero) Then rstVendas!numero = !numero
                        If Not IsNull(!Complemento) Then rstVendas!Complemento = !Complemento
                        If Not IsNull(!Bairro) Then rstVendas!Bairro = !Bairro
                        If Not IsNull(!Cidade) Then rstVendas!Cidade = !Cidade
                        If Not IsNull(!Estado) Then rstVendas!Estado = !Estado
                        If Not IsNull(!Email) Then rstVendas!Email = !Email
                        If Not IsNull(!Observacao) Then rstVendas!Observacao = !Observacao
                        If Not IsNull(!ValorComissao) Then rstVendas!ValorComissao = !ValorComissao
                        If Not IsNull(!MelhorDia) Then rstVendas!MelhorDia = !MelhorDia
                        If Not IsNull(!ID_Banco) Then rstVendas!ID_Banco = !ID_Banco
                        If Not IsNull(!Agencia) Then rstVendas!Agencia = !Agencia
                        If Not IsNull(!ContaCorrente) Then rstVendas!ContaCorrente = !ContaCorrente
                        If Not IsNull(!ObservacaoComissao) Then rstVendas!ObservacaoComissao = !ObservacaoComissao
                        'If IsNull(!FlagPrincipal) Then rstVendas!FlagPrincipal = !FlagPrincipal
                        'If IsNull(!Foto) Then rstVendas!Foto = !Foto
                        If Not IsNull(!DataCadastro) Then rstVendas!DataCadastro = !DataCadastro
                        rstVendas.Update
                        ID = rstVendas!ID_Representante
                        
                        Let Telefone1 = "(" & IIf(IsNull(!DDD1), vbNullString, !DDD1) & ")" & IIf(IsNull(!Telefone1), vbNullString, !Telefone1)
                        Let Telefone2 = "(" & IIf(IsNull(!DDD2), vbNullString, !DDD2) & ")" & IIf(IsNull(!Telefone2), vbNullString, !Telefone2)
                        Let Celular = IIf(IsNull(!Celular), vbNullString, !Celular)
                        Let Fax = IIf(IsNull(!Fax), vbNullString, !Fax)
                        Let Contato = IIf(IsNull(!Contato), vbNullString, !Contato)
                        For CountFor = 1 To 4
                            rstContatos.AddNew
                            rstContatos!ID_Empresa = EmpresaID
                            rstContatos!ID_Representante = ID
                            rstContatos!ID_TipoContato = Choose(CountFor, 1, 1, 3, 2)
                            rstContatos!Descricao = Choose(CountFor, Telefone1, Telefone2, Celular, Fax)
                            txtContato.Text = Choose(CountFor, Telefone1, Telefone2, Celular, Fax)
                            txtContato.Refresh
                            If Trim(Contato) <> vbNullString Then rstContatos!Contato = Contato
                            rstContatos!DataCadastro = Date
                            rstContatos.Update
                        Next
                        
                        txtPara.Text = !Nome
                        txtPara.Refresh
                        .MoveNext
                Loop
           End With
           rstAntiga.Close
           rstVendas.Close
           rstContatos.Close
           
           Set rstAntiga = Nothing
           Set rstVendas = Nothing
           Set rstContatos = Nothing
           
           MsgBox "Transferencia de Representante Concluido", vbOKOnly, "Transferencia"
        ElseIf OptionTable(1).Value Then
           rstAntiga.Open "Select * From Cadastro_Transportadora", , adOpenForwardOnly, adLockReadOnly
           rstVendas.Open "Select * From Vendas_CadastroTransportadora", , adOpenKeyset, adLockOptimistic
           rstContatos.Open "Select * From Vendas_CadastroTransportadoraContatos", , adOpenKeyset, adLockOptimistic
           rstEmail.Open "Select * From Vendas_CadastroTransportadoraEmails", , adOpenKeyset, adLockOptimistic
           
           With rstAntiga
                Do While Not .EOF
                        txtTransferenciaDe.Text = !Nome
                        txtTransferenciaDe.Refresh
                        rstVendas.AddNew
                        rstVendas!ID_Empresa = EmpresaID
                        If Not IsNull(!Codigo) Then rstVendas!Codigo = !Codigo
                        If Not IsNull(!Cnpj) Then rstVendas!Cnpj = !Cnpj
                        If Not IsNull(!InscricaoEstadual) Then rstVendas!InscricaoEstadual = !InscricaoEstadual
                        If Not IsNull(!Nome) Then rstVendas!Nome = !Nome
                        If Not IsNull(!Fantasia) Then rstVendas!Fantasia = !Fantasia
                        If Not IsNull(!CEP) Then rstVendas!CEP = !CEP
                        If Not IsNull(!Endereco) Then rstVendas!Endereco = !Endereco
                        If Not IsNull(!numero) Then rstVendas!numero = !numero
                        If Not IsNull(!Complemento) Then rstVendas!Complemento = !Complemento
                        If Not IsNull(!Bairro) Then rstVendas!Bairro = !Bairro
                        If Not IsNull(!Cidade) Then rstVendas!Cidade = !Cidade
                        If Not IsNull(!Estado) Then rstVendas!Estado = !Estado
                        If Not IsNull(!Observacao) Then rstVendas!Observacao = !Observacao
                        If Not IsNull(!CepCobranca) Then rstVendas!CepCobranca = !CepCobranca
                        If Not IsNull(!EnderecoCobranca) Then rstVendas!EnderecoCobranca = !EnderecoCobranca
                        If Not IsNull(!NumeroCobranca) Then rstVendas!NumeroCobranca = !NumeroCobranca
                        If Not IsNull(!ComplementoCobranca) Then rstVendas!ComplementoCobranca = !ComplementoCobranca
                        If Not IsNull(!BairroCobranca) Then rstVendas!BairroCobranca = !BairroCobranca
                        If Not IsNull(!CidadeCobranca) Then rstVendas!CidadeCobranca = !CidadeCobranca
                        If Not IsNull(!EstadoCobranca) Then rstVendas!EstadoCobranca = !EstadoCobranca
                        If Not IsNull(!ObservacaoCobranca) Then rstVendas!ObservacaoCobranca = !ObservacaoCobranca
                        Let Telefone1 = "(" & IIf(IsNull(!DDD1), vbNullString, !DDD1) & ")" & IIf(IsNull(!Telefone1), vbNullString, !Telefone1)
                        Let Telefone2 = "(" & IIf(IsNull(!DDD2), vbNullString, !DDD2) & ")" & IIf(IsNull(!Telefone2), vbNullString, !Telefone2)
                        Let Telefone3 = "(" & IIf(IsNull(!DDD3), vbNullString, !DDD3) & ")" & IIf(IsNull(!Telefone3), vbNullString, !Telefone3)
                        Let Telefone4 = "(" & IIf(IsNull(!DDD4), vbNullString, !DDD4) & ")" & IIf(IsNull(!Telefone4), vbNullString, !Telefone4)
                        Let Celular = "(" & IIf(IsNull(!DDDCelular), vbNullString, !DDDCelular) & ")" & IIf(IsNull(!Celular), vbNullString, !Celular)
                        Let Fax = "(" & IIf(IsNull(!DDDFax), vbNullString, !DDDFax) & ")" & IIf(IsNull(!Fax), vbNullString, !Fax)
                        Contato = IIf(IsNull(!Contato), vbNullString, !Contato)
                        Email = IIf(IsNull(!Email), vbNullString, !Email)
                        Homepage = IIf(IsNull(!Homepage), vbNullString, !Homepage)
                        If Not IsNull(!DataCadastro) Then rstVendas!DataCadastro = !DataCadastro
                        rstVendas.Update
                        ID = rstVendas!ID_Transportadora
                        
                        Let Telefone1 = "(" & IIf(IsNull(!DDD1), vbNullString, !DDD1) & ")" & IIf(IsNull(!Telefone1), vbNullString, !Telefone1)
                        Let Telefone2 = "(" & IIf(IsNull(!DDD2), vbNullString, !DDD2) & ")" & IIf(IsNull(!Telefone2), vbNullString, !Telefone2)
                        Let Telefone3 = "(" & IIf(IsNull(!DDD3), vbNullString, !DDD3) & ")" & IIf(IsNull(!Telefone3), vbNullString, !Telefone3)
                        Let Telefone4 = "(" & IIf(IsNull(!DDD4), vbNullString, !DDD4) & ")" & IIf(IsNull(!Telefone4), vbNullString, !Telefone4)
                        Let Celular = IIf(IsNull(!Celular), vbNullString, !Celular)
                        Let Fax = IIf(IsNull(!Fax), vbNullString, !Fax)
                        Let Contato = IIf(IsNull(!Contato), vbNullString, !Contato)
                        
                        For CountFor = 1 To 6
                            rstContatos.AddNew
                            rstContatos!ID_Empresa = EmpresaID
                            rstContatos!ID_Transportadora = ID
                            rstContatos!ID_TipoContato = Choose(CountFor, 1, 1, 1, 1, 3, 2)
                            rstContatos!Descricao = Choose(CountFor, Telefone1, Telefone2, Telefone3, Telefone4, Celular, Fax)
                            txtContato.Text = Choose(CountFor, Telefone1, Telefone2, Telefone3, Telefone4, Celular, Fax)
                            txtContato.Refresh
                            If Trim(Contato) <> vbNullString Then rstContatos!Contato = Contato
                            rstContatos!DataCadastro = Date
                            rstContatos.Update
                        Next
                        
                        If Trim(Email) <> vbNullString Then
                            rstEmail.AddNew
                            rstEmail!ID_Empresa = EmpresaID
                            rstEmail!ID_Transportadora = ID
                            If Trim(Contato) <> vbNullString Then rstEmail!Contato = Contato
                            rstEmail!Email = Email
                            txtEmail.Text = Email
                            txtEmail.Refresh
                            rstEmail!Homepage = Homepage
                            rstEmail!DataCadastro = Date
                            rstEmail.Update
                        End If
                        
                        txtPara.Text = !Nome
                        txtPara.Refresh
                        .MoveNext
                Loop
           End With
           rstAntiga.Close
           rstVendas.Close
           rstContatos.Close
           
           Set rstAntiga = Nothing
           Set rstVendas = Nothing
           Set rstContatos = Nothing
           
           MsgBox "Transferencia de Transportadora Concluido", vbOKOnly, "Transferencia"
        ElseIf OptionTable(2).Value Then
           rstAntiga.Open "Select * From Cadastro_Clientes", , adOpenForwardOnly, adLockReadOnly
           rstVendas.Open "Select * From Cadastro_Clientes", , adOpenKeyset, adLockOptimistic
           rstContatos.Open "Select * From Cadastro_ClientesContatos", , adOpenKeyset, adLockOptimistic
           rstEmail.Open "Select * From Cadastro_ClientesEmails", , adOpenKeyset, adLockOptimistic
           
           With rstAntiga
                Do While Not .EOF
                        txtTransferenciaDe.Text = !Nome
                        txtTransferenciaDe.Refresh
                        rstVendas.AddNew
                        rstVendas!ID_Empresa = EmpresaID
                        If Not IsNull(!Codigo) Then rstVendas!Codigo = !Codigo
                        If Not IsNull(!Cnpj) Then rstVendas!Cnpj = !Cnpj
                        If Not IsNull(!InscricaoEstadual) Then rstVendas!InscricaoEstadual = !InscricaoEstadual
                        If Not IsNull(!Nome) Then rstVendas!Nome = !Nome
                        If Not IsNull(!Fantasia) Then rstVendas!Fantasia = !Fantasia
                        If Not IsNull(!CEP) Then rstVendas!CEP = !CEP
                        If Not IsNull(!Endereco) Then rstVendas!Endereco = !Endereco
                        If Not IsNull(!numero) Then rstVendas!numero = !numero
                        If Not IsNull(!Complemento) Then rstVendas!Complemento = !Complemento
                        If Not IsNull(!Bairro) Then rstVendas!Bairro = !Bairro
                        If Not IsNull(!Cidade) Then rstVendas!Cidade = !Cidade
                        If Not IsNull(!Estado) Then rstVendas!Estado = !Estado
                        If Not IsNull(!Observacao) Then rstVendas!Observacao = !Observacao
                        If Not IsNull(!CepCobranca) Then rstVendas!CepCobranca = !CepCobranca
                        If Not IsNull(!EnderecoCobranca) Then rstVendas!EnderecoCobranca = !EnderecoCobranca
                        If Not IsNull(!NumeroCobranca) Then rstVendas!NumeroCobranca = !NumeroCobranca
                        If Not IsNull(!ComplementoCobranca) Then rstVendas!ComplementoCobranca = !ComplementoCobranca
                        If Not IsNull(!BairroCobranca) Then rstVendas!BairroCobranca = !BairroCobranca
                        If Not IsNull(!CidadeCobranca) Then rstVendas!CidadeCobranca = !CidadeCobranca
                        If Not IsNull(!EstadoCobranca) Then rstVendas!EstadoCobranca = !EstadoCobranca
                        If Not IsNull(!ObservacaoCobranca) Then rstVendas!ObservacaoCobranca = !ObservacaoCobranca
                        Let Telefone1 = "(" & IIf(IsNull(!DDD1), vbNullString, !DDD1) & ")" & IIf(IsNull(!Telefone1), vbNullString, !Telefone1)
                        Let Telefone2 = "(" & IIf(IsNull(!DDD2), vbNullString, !DDD2) & ")" & IIf(IsNull(!Telefone2), vbNullString, !Telefone2)
                        Let Telefone3 = "(" & IIf(IsNull(!DDD3), vbNullString, !DDD3) & ")" & IIf(IsNull(!Telefone3), vbNullString, !Telefone3)
                        Let Telefone4 = "(" & IIf(IsNull(!DDD4), vbNullString, !DDD4) & ")" & IIf(IsNull(!Telefone4), vbNullString, !Telefone4)
                        Let Celular = "(" & IIf(IsNull(!DDDCelular), vbNullString, !DDDCelular) & ")" & IIf(IsNull(!Celular), vbNullString, !Celular)
                        Let Fax = "(" & IIf(IsNull(!DDDFax), vbNullString, !DDDFax) & ")" & IIf(IsNull(!Fax), vbNullString, !Fax)
                        Contato = IIf(IsNull(!Contato), vbNullString, !Contato)
                        Email = IIf(IsNull(!Email), vbNullString, !Email)
                        Homepage = IIf(IsNull(!Homepage), vbNullString, !Homepage)
                        If Not IsNull(!DataCadastro) Then rstVendas!DataCadastro = !DataCadastro
                        rstVendas.Update
                        ID = rstVendas!ID_Cliente
                        
                        Let Telefone1 = "(" & IIf(IsNull(!DDD1), vbNullString, !DDD1) & ")" & IIf(IsNull(!Telefone1), vbNullString, !Telefone1)
                        Let Telefone2 = "(" & IIf(IsNull(!DDD2), vbNullString, !DDD2) & ")" & IIf(IsNull(!Telefone2), vbNullString, !Telefone2)
                        Let Telefone3 = "(" & IIf(IsNull(!DDD3), vbNullString, !DDD3) & ")" & IIf(IsNull(!Telefone3), vbNullString, !Telefone3)
                        Let Telefone4 = "(" & IIf(IsNull(!DDD4), vbNullString, !DDD4) & ")" & IIf(IsNull(!Telefone4), vbNullString, !Telefone4)
                        Let Celular = IIf(IsNull(!Celular), "()", !Celular)
                        Let Fax = IIf(IsNull(!Fax), "()", !Fax)
                        Let Contato = IIf(IsNull(!Contato), vbNullString, !Contato)
                        
                        For CountFor = 1 To 6
                            rstContatos.AddNew
                            rstContatos!ID_Empresa = EmpresaID
                            rstContatos!ID_Cliente = ID
                            rstContatos!ID_TipoContato = Choose(CountFor, 1, 1, 1, 1, 3, 2)
                            rstContatos!Descricao = Choose(CountFor, Telefone1, Telefone2, Telefone3, Telefone4, Celular, Fax)
                            txtContato.Text = Choose(CountFor, Telefone1, Telefone2, Telefone3, Telefone4, Celular, Fax)
                            txtContato.Refresh
                            If Trim(Contato) <> vbNullString Then rstContatos!Contato = Contato
                            rstContatos!DataCadastro = Date
                            rstContatos.Update
                        Next
                        
                        If Trim(Email) <> vbNullString Then
                            rstEmail.AddNew
                            rstEmail!ID_Empresa = EmpresaID
                            rstEmail!ID_Cliente = ID
                            If Trim(Contato) <> vbNullString Then rstEmail!Contato = Contato
                            rstEmail!Email = Email
                            txtEmail.Text = Email
                            txtEmail.Refresh
                            If Trim(Homepage) <> vbNullString Then rstEmail!Homepage = Homepage
                            rstEmail!DataCadastro = Date
                            rstEmail.Update
                        End If
                        
                        txtPara.Text = !Nome
                        txtPara.Refresh
                        .MoveNext
                Loop
           End With
           rstAntiga.Close
           rstVendas.Close
           rstContatos.Close
           
           Set rstAntiga = Nothing
           Set rstVendas = Nothing
           Set rstContatos = Nothing
           
           MsgBox "Transferencia de Transportadora Concluido", vbOKOnly, "Transferencia"
        End If
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub CommandButton_Click(Index As Integer)
        Select Case Index
               Case 0: SToTransfer
               Case 1: SToExit
        End Select
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoForm_Load
        End If

        S_Message "Acionando Janela da Tabela de TipoCarteira..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                  Show

        S_EndOFMessage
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

