Attribute VB_Name = "BasControleAcessos"
Rem *** CONTROLE DE ACESSO DO SISTEMA ***
Public Sub S_ControleAcesso()
        'verificar serial do HD
'        Let HDSerialNumber = F_DecryptText(F_ReadINI("C:\Windows\ADMF32.ini", "SN", "Number"), "Password")
'        If FSO.GetDrive("C:").SerialNumber <> HDSerialNumber Then
'           S_ErroBox "Número Serial do sistem alterado, informe a seu suporte", _
'                         "Númerio Serial Adulterado indica cópia pirata", _
'                         "CÓPIA PIRATA - CÓPIA PIRATA - CÓPIA PIRATA"
'           End
'        End If
'
''        Let pControleDeLiberacaoExpired = IIf(F_ReadINI(PathLicenca, "RegisteredUser", "Expired") = vbNullString, False, F_ReadINI(PathLicenca, "RegisteredUser", "Expired"))
''        If F_ReadINI(PathLicenca, "RegisteredUser", "DateExpired") = vbNullString Then
''           S_ErroBox "Erro de inicialização.   Atualize o sistema.  Contate seu suporte para atualiza-lo.", _
''                         "Pelas normas contratuais, você deve atualizar a versão do seu sistema.", _
''                         "Versão não atualizada !"
''           End
''       Else
''           Let pControleDeLiberacao = F_DecryptText(F_ReadINI(PathLicenca, "RegisteredUser", "DateExpired"), "Password")
''           If pControleDeLiberacaoExpired Then
''              S_ErroBox "Erro de inicialização.   Atualize o sistema.  Contate seu suporte para atualiza-lo.", _
''                            "Pelas normas contratuais, você deve atualizar a versão do seu sistema.", _
''                            "Versão não atualizada !"
''              End
''           ElseIf Format(CDate(pControleDeLiberacao), "dd/mm/aa") = Format(Now, "dd/mm/aa") Then
''                   S_ErroBox "Seu sistema esta desatualizado.  Contate seu suporte para atualiza-lo.", _
''                                 "Pelas normas contratuais, você deve atualizar a versão do seu sistema.", _
''                                 "Versão não atualizada !"
''                   S_WriteINI PathLicenca, "RegisteredUser", "Expired", True
''                   End
''           End If
''        End If
'    End If
End Sub
Rem *************************************


Public Sub S_Configuracoes()
        On Error GoTo ErroConfirguracoes
        S_Message "Abrindo banco de dados..."
                  Dim rstConfiguracaoFaturamento As New ADODB.Recordset
                  Let SqlView = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
                  
                  Set rstConfiguracaoFaturamento = CreateObject("ADODB.RecordSet")
                  Set rstConfiguracaoFaturamento.ActiveConnection = CnnConexao
                      rstConfiguracaoFaturamento.Open SqlView, , adOpenKeyset, adCmdTable
                      
                  With rstConfiguracaoFaturamento
                         FlagModuloMObile = IIf(!FlagModuloMObile, True, False)
                         FlagModuloManutencao = IIf(!FlagModuloManutencao, True, False)
                         FlagPrazoLocacaoInclusive = !FlagPrazoLocacaoInclusive
                         FlagControleSerieFaturas = !FlagControleSerieFaturas
                         FlagDescricaoUnicaFatura = !FlagDescricaoUnicaFatura
                         SubGrupoPadrao = !ID_ClientePadraoPedidoBalcao
                  End With
                  rstConfiguracaoFaturamento.Close
                  Set rstConfiguracaoFaturamento = Nothing
                  
ErroConfirguracoes:
                 S_EndOFMessage
End Sub


Public Sub S_EmpresaAtiva()
       Rem ***
       Dim rstEmpresa As New ADODB.Recordset
       Dim rstEmpresaContato As New ADODB.Recordset
                   
       Dim IDEmpresa As Integer
                   
       If F_ResearchTables("Cadastro_Empresas") Then
'          Set rstEmpresaContato = CreateObject("ADODB.RecordSet")
'          Set rstEmpresaContato.ActiveConnection = CnnConexao
'          rstEmpresaContato.Open "Select * From Cadastro_EmpresasContatos Where ((Cadastro_EmpresasContatos.FlagExclusao)=False)", _
'                                 CnnConexao, adOpenKeyset, adCmdTable
                                              
          Set rstEmpresa = CreateObject("ADODB.RecordSet")
          Set rstEmpresa.ActiveConnection = CnnConexao
          rstEmpresa.Open "Select * From Cadastro_Empresas Where ((Cadastro_Empresas.FlagExclusao)=False)", _
                                             CnnConexao, adOpenKeyset, adCmdTable
          With rstEmpresa
               If .RecordCount = 0 Then
                  S_ErroBox "Não Existe empresa Ativa.", _
                            "É necessário ter uma Empresa cadastra.  Cadastre sua empresa agora.", _
                            "Sem empresas cadastrada."
                  'Fecha a tabela
                  .Close
                  Set rstEmpresa = Nothing
                  
                  'Fechar as opções do menu
                  Menu_Cadastros.Enabled = False
                  Menu_Eventos.Enabled = False
                  Menu_Financeiro.Enabled = False
                  'Menu_Relatorios.Enabled = False
                  Menu_Ferramentas.Enabled = False
                                        
                  'Fechar icones
                  Dim CountToolBar As Integer
                  For CountToolBar = 1 To ToolBarMenu.Buttons.Count - 1
                      ToolBarMenu.Buttons(CountToolBar).Enabled = False
                  Next

                  'Chama a empresa para cadastrar
                  Empresas.Show
               Else
                  .MoveLast: .MoveFirst
                  EmpresaID = !ID_Empresa
                  rstEmpresa.Close
                  Set rstEmpresa = Nothing
               End If
           End With
       End If
End Sub
Rem **************************************************************


