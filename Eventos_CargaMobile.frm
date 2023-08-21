VERSION 5.00
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Eventos_CargaMobile 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Carga Inicial Mobile"
   ClientHeight    =   7110
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11340
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7110
   ScaleWidth      =   11340
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   6975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11295
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   1215
         Index           =   1
         Left            =   1440
         TabIndex        =   1
         ToolTipText     =   "Gerar Txt para carga no Mobile"
         Top             =   2640
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   2143
         Caption         =   "Enviar Dados Mobile"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_CargaMobile.frx":0000
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   1215
         Index           =   0
         Left            =   5280
         TabIndex        =   2
         ToolTipText     =   "Sair da consulta"
         Top             =   2640
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   2143
         Caption         =   "Sair             "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_CargaMobile.frx":01E9
         BackColor       =   14215660
      End
   End
End
Attribute VB_Name = "Eventos_CargaMobile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub SToExit()
        Unload Me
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
            
errGoForm_Load:
        S_EndOFMessage
End Sub
Private Sub mcroundbuttonMenu_Click(Index As Integer)
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        Select Case Index
               Case 0: SToExit
               Case 1: GerarDados
        End Select
End Sub

Function GerarDados()

On Error GoTo ErrorGerarDados
         Dim Exportar As String
         Dim rstExportar As New ADODB.Recordset
         Dim SQLExportar As String
         GerarDados = FreeFile
        
          Resultado = Dir$(App.Path & "\EmpresaMobile.txt")
         If Resultado <> "" Then Kill App.Path & "\EmpresaMobile.txt"
         Open App.Path & "\EmpresaMobile.txt" For Append As #GerarDados


         'Empresa
         Let SQLExportar = "Select * from Cadastro_Empresas where FlagExclusao = False order by Nome"
         Set rstExportar = CreateObject("ADODB.Recordset")
         Set rstExportar.ActiveConnection = CnnConexao
             rstExportar.Open SQLExportar, , adOpenForwardOnly, adLockReadOnly
         With rstExportar
             If .RecordCount > 0 Then
                .MoveFirst
                Do While Not .EOF
                        If !cep = "_____-___" Then
                           axCep = ""
                        Else
                           axCep = !cep
                        End If
                        
                        Print #GerarDados, EmpresaID & ";" & !ID_Empresa & ";" & !CNPJ & ";" & !InscricaoEstadual & ";" & !Nome & ";" & !Fantasia & ";" & axCep & ";" & !Endereco & ";" & !numero & ";" & _
                                          !Complemento & ";" & !Bairro & ";" & !Cidade & ";" & !Estado & ";" & !Observacao & ";" & !Telefone & ";"; !EmailEmpresa & ";" & !Site
                        .MoveNext
                Loop
                Close #GerarDados
             End If
         End With
        
        
          GerarDados = FreeFile
         Resultado = Dir$(App.Path & "\ClientesMobile.txt")
         If Resultado <> "" Then Kill App.Path & "\ClientesMobile.txt"
         Open App.Path & "\ClientesMobile.txt" For Append As #GerarDados


         'Clientes
         Let SQLExportar = "Select * from Cadastro_Clientes where FlagExclusao = False order by Nome"
         Set rstExportar = CreateObject("ADODB.Recordset")
         Set rstExportar.ActiveConnection = CnnConexao
             rstExportar.Open SQLExportar, , adOpenForwardOnly, adLockReadOnly
         With rstExportar
             If .RecordCount > 0 Then
                .MoveFirst
                Do While Not .EOF
                        If !cep = "_____-___" Then
                           axCep = ""
                        Else
                           axCep = !cep
                        End If
                        
                        Print #GerarDados, EmpresaID & ";" & !ID_Cliente & ";" & !CNPJ & ";" & !InscricaoEstadual & ";" & !Nome & ";" & !Fantasia & ";" & axCep & ";" & !Endereco & ";" & !numero & ";" & _
                                          !Complemento & ";" & !Bairro & ";" & !Cidade & ";" & !Estado & ";" & !Telefone & ";" & !Celular & ";" & !email & ";" & !Site & ";" & !Contato
                        .MoveNext
                Loop
                Close #GerarDados
             End If
         End With
         
         GerarDados = FreeFile
         Resultado = Dir$(App.Path & "\ObrasMobile.txt")
         If Resultado <> "" Then Kill App.Path & "\ObrasMobile.txt"
         Open App.Path & "\ObrasMobile.txt" For Append As #GerarDados


         'Obras
         Let SQLExportar = "Select * from Vendas_CadastroObras where FlagExclusao = False order by Nome"
         Set rstExportar = CreateObject("ADODB.Recordset")
         Set rstExportar.ActiveConnection = CnnConexao
             rstExportar.Open SQLExportar, , adOpenForwardOnly, adLockReadOnly
         With rstExportar
             If .RecordCount > 0 Then
                .MoveFirst
                Do While Not .EOF
                        If !cep = "_____-___" Then
                           axCep = ""
                        Else
                           axCep = !cep
                        End If
                        Print #GerarDados, EmpresaID & ";" & !ID_Obras & ";" & !ID_Cliente & ";" & !CEI & ";" & !Nome & ";" & !Fantasia & ";" & !Endereco & ";" & !numero & ";" & !Complemento & ";" _
                                       & !Bairro & ";" & !Cidade & ";" & !Estado & ";" & axCep & ";" & !Telefone & ";" & !Celular & ";" & !Contato & ";" & !email
                        .MoveNext
                Loop
                Close #GerarDados
             End If
         End With
         
         'Equipamentos
         GerarDados = FreeFile
         Resultado = Dir$(App.Path & "\EquipamentosMobile.txt")
         If Resultado <> "" Then Kill App.Path & "\EquipamentosMobile.txt"
         Open App.Path & "\EquipamentosMobile.txt" For Append As #GerarDados
         Let SQLExportar = "Select * from Vendas_CadastroProdutos where FlagExclusao = False order by DescricaoResumida"
         Set rstExportar = CreateObject("ADODB.Recordset")
         Set rstExportar.ActiveConnection = CnnConexao
             rstExportar.Open SQLExportar, , adOpenForwardOnly, adLockReadOnly
         Dim EstoqueAtual As Long
         With rstExportar
             If .RecordCount > 0 Then
                .MoveFirst
                Do While Not .EOF
                        If !FlagControlarEstoque Then
                             If Not IsNull(!Estoque) And Not IsNull(!EmObras) And Not IsNull(!EmManutencao) Then
                                   EstoqueAtual = !Estoque - !EmObras - !EmManutencao
                             Else
                                    EstoqueAtual = 0
                             End If
                        Else
                             EstoqueAtual = FSaldoAtual(!ID_Produto, False)
                        End If
                           
                         Print #GerarDados, !ID_Produto & ";" & EmpresaID & ";" & !Codigo & ";" & !DescricaoResumida & ";" & !ID_Marca & ";" & !ID_Unidade & ";" & !ID_TipoDeProduto & ";" & !ID_LinhaDoProduto & ";" & AjustaNum(!Peso, 2) & ";" & !NCM & ";" & EstoqueAtual
                                      
                        .MoveNext
                Loop
                Close #GerarDados
             End If
         End With
         
         'Lista de Preços
         GerarDados = FreeFile
         Resultado = Dir$(App.Path & "\EquipamentosPrecosMobile.txt")
         If Resultado <> "" Then Kill App.Path & "\EquipamentosPrecosMobile.txt"
         Open App.Path & "\EquipamentosPrecosMobile.txt" For Append As #GerarDados
         Let SQLExportar = "Select * from Vendas_CadastroProdutosFaixas where FlagExclusao = False order by ID_Produto"
         Set rstExportar = CreateObject("ADODB.Recordset")
         Set rstExportar.ActiveConnection = CnnConexao
             rstExportar.Open SQLExportar, , adOpenForwardOnly, adLockReadOnly
         With rstExportar
             If .RecordCount > 0 Then
                .MoveFirst
                Do While Not .EOF
                         Print #GerarDados, !ID_Faixa & ";" & EmpresaID & ";" & !ID_Produto & ";" & !Faixa & ";" & AjustaNum(!Valor, 2) & ";" & AjustaNum(!ValorAdicional, 2)
                                      
                        .MoveNext
                Loop
                Close #GerarDados
             End If
         End With
         
         
         
         'Marca
          GerarDados = FreeFile
         Resultado = Dir$(App.Path & "\MarcasMobile.txt")
         If Resultado <> "" Then Kill App.Path & "\MarcasMobile.txt"
         Open App.Path & "\MarcasMobile.txt" For Append As #GerarDados
         Let SQLExportar = "Select * from SystemTabela_Marca where FlagExclusao = False order by Descricao"
         Set rstExportar = CreateObject("ADODB.Recordset")
         Set rstExportar.ActiveConnection = CnnConexao
             rstExportar.Open SQLExportar, , adOpenForwardOnly, adLockReadOnly
         With rstExportar
             If .RecordCount > 0 Then
                .MoveFirst
                Do While Not .EOF
                         Print #GerarDados, !ID_Marca & ";" & EmpresaID & ";" & !Descricao
                                      
                        .MoveNext
                Loop
                Close #GerarDados
             End If
         End With
         
         'Unidade
          GerarDados = FreeFile
         Resultado = Dir$(App.Path & "\UnidadesMobile.txt")
         If Resultado <> "" Then Kill App.Path & "\UnidadesMobile.txt"
         Open App.Path & "\UnidadesMobile.txt" For Append As #GerarDados
         Let SQLExportar = "Select * from Vendas_TabelaUnidadeDeMedidas where FlagExclusao = False order by Sigla"
         Set rstExportar = CreateObject("ADODB.Recordset")
         Set rstExportar.ActiveConnection = CnnConexao
             rstExportar.Open SQLExportar, , adOpenForwardOnly, adLockReadOnly
         With rstExportar
             If .RecordCount > 0 Then
                .MoveFirst
                Do While Not .EOF
                         Print #GerarDados, !ID_UnidadeDeMedidas & ";" & EmpresaID & ";" & !Sigla
                                      
                        .MoveNext
                Loop
                Close #GerarDados
             End If
         End With
         
         
         'Tipo de Produto - Familia
          GerarDados = FreeFile
         Resultado = Dir$(App.Path & "\FamiliaEquipamentoMobile.txt")
         If Resultado <> "" Then Kill App.Path & "\FamiliaEquipamentoMobile.txt"
         Open App.Path & "\FamiliaEquipamentoMobile.txt" For Append As #GerarDados
         Let SQLExportar = "Select * from SystemTabelaCbo_TipoDeProduto where FlagExclusao = False order by Descricao"
         Set rstExportar = CreateObject("ADODB.Recordset")
         Set rstExportar.ActiveConnection = CnnConexao
             rstExportar.Open SQLExportar, , adOpenForwardOnly, adLockReadOnly
         With rstExportar
             If .RecordCount > 0 Then
                .MoveFirst
                Do While Not .EOF
                         Print #GerarDados, !ID_TipoDeProduto & ";" & EmpresaID & ";" & !Descricao
                                      
                        .MoveNext
                Loop
                Close #GerarDados
             End If
         End With
         
         
         MsgBox "Arquivos Gerados com Sucesso", vbExclamation, "Exportação de Dados"
  
         Exit Function
         

ErrorGerarDados:
        MsgBox "Problemas ao gerar Arquivos para Mobile", vbExclamation, "Erro nos Dados"
        
End Function
Private Function FSaldoAtual(argID As Long, ControlaEstoque As Boolean) As Integer
         Dim rstEstoque As New ADODB.Recordset
         Dim cmdEstoque As New ADODB.Command
         Dim EstoqueAtual  As Integer
         If ControlaEstoque Then

                Dim Estoque, EmManutencao, EmObras As Integer
                
                Set cmdEstoque.ActiveConnection = CnnConexao
                    cmdEstoque.CommandText = "SPReturn_EquipamentoEmObras"
                Set rstEstoque = cmdEstoque.Execute(, argID, adCmdStoredProc)
                With rstEstoque
                      If Not .EOF Then
                              If Not IsNull(!EmObras) Then EmObras = !EmObras
                                 
                      End If
                       .Close
                       Set rstEstoque = Nothing
                       Set cmdEstoque = Nothing
                 End With
                 
                 Set cmdEstoque.ActiveConnection = CnnConexao
                     cmdEstoque.CommandText = "SPReturn_EquipamentoEmManutencao"
                 Set rstEstoque = cmdEstoque.Execute(, argID, adCmdStoredProc)
                 With rstEstoque
                      If Not .EOF Then
                              If Not IsNull(!EmManutencao) Then EmManutencao = !EmManutencao
                                 
                      End If
                       .Close
                       Set rstEstoque = Nothing
                       Set cmdEstoque = Nothing
                 End With
         
                  FSaldoAtual = CDbl(Estoque) - CDbl(EmObras) - CDbl(EmManutencao)
        Else
        
                Set cmdEstoque.ActiveConnection = CnnConexao
                    cmdEstoque.CommandText = "SP_ReturnEquipamentoEstoque"
                Set rstEstoque = cmdEstoque.Execute(, argID, adCmdStoredProc)
                With rstEstoque
                      If Not .EOF Then
                              If Not IsNull(!EstoqueAtual) Then EstoqueAtual = !EstoqueAtual
                                 
                      End If
                End With
                EstoqueAtual = EstoqueAtual
        End If
 

End Function
