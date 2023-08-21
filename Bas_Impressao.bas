Attribute VB_Name = "BasImpressao"
Dim cmdTempEquipamentos As New ADODB.Command
Dim cmdTempAcessorios As New ADODB.Command
Dim rstTempAcessorios As New ADODB.Recordset
Dim rstTempEquipamentos As New ADODB.Recordset


Public Function FtoCarregaEquipamentos(IDOrcamento As Long) As Boolean
         On Error GoTo ErroCarregaEquipamentos
         Dim quantidade As Double
         Set cmdTempEquipamentos.ActiveConnection = CnnConexao
             cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
         Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(IDOrcamento, EmpresaID), adCmdStoredProc)
         With rstTempEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            If !Codigo <> vbNullString Then
                                     If !QuantidadeDevolvida > 0 Then
                                         quantidade = !quantidade - !QuantidadeDevolvida
                                     Else
                                       quantidade = !quantidade
                                     End If
                                    If quantidade > 0 Then
                                           CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Patrimonio, Unidade, Quantidade, Unitario, Total, ValorEquipamento) " & _
                                                              "Values " & _
                                                              "(" & EmpresaID & ", " & IDOrcamento & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !PATRIMONIO & "', '" & !UnidadeMedida & "', " & Replace(quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ", " & Replace(Replace(!Preco, ".", ""), ",", ".") & ")"
                                    End If
                            End If
                            .MoveNext
                   Loop
                End If
                .Requery
                .Close
                Set rstTempEquipamentos = Nothing
                Set cmdTempEquipamentos = Nothing
         End With
         FtoCarregaEquipamentos = True
         Exit Function
ErroCarregaEquipamentos:
         FtoCarregaEquipamentos = False
End Function
Public Function FtoCarregaAcessorios(IDOrcamento As Long) As Boolean
        On Error GoTo ErroCarregaAcessorios
        Set cmdTempAcessorios.ActiveConnection = CnnConexao
            cmdTempAcessorios.CommandText = "SPVendas_ReturnPedidosAcessorios"
        Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(IDOrcamento, EmpresaID), adCmdStoredProc)
        Dim AxUnidade As String
        Dim quantidade As Double
        With rstTempAcessorios
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                     If !ID_Acessorio <> vbNullString Then
                            AxUnidade = "PC"
                            If Not IsNull(!Unidade) Then AxUnidade = !Unidade
                            If !QuantidadeDevolvida > 0 Then
                                  quantidade = !quantidade - !QuantidadeDevolvida
                            Else
                                   quantidade = !quantidade
                            End If
                            CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total, ValorEquipamento) " & _
                                               "Values " & _
                                               "(" & EmpresaID & ", " & IDOrcamento & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & AxUnidade & "', " & Replace(quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ", " & Replace(Replace(!ValorReposicao, ".", ""), ",", ".") & ")"
                     End If
                     .MoveNext
                Loop
             End If
             .Requery
             .Close
             Set rstTempAcessorios = Nothing
             Set cmdTempAcessorios = Nothing
        End With
        FtoCarregaAcessorios = True
        Exit Function
ErroCarregaAcessorios:
        FtoCarregaAcessorios = False
End Function

Public Sub SImprimirContrato(IDOrcamento As Long, FlagPatrimonio As Boolean)
       On Error Resume Next
        
       If IDOrcamento = 0 Then
            S_ErroBox "Para gerar Contrato, primeiro Grave o pedido.", _
                      "Contrato não informado.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        CnnConexao.Execute "Delete * from Temp_Relatorio"
        Rem *** CARREGANDO ITENS DE EQUIPAMENTOS ***
        FtoCarregaEquipamentos IDOrcamento
        Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
        FtoCarregaAcessorios IDOrcamento
       
       S_RegistraLogErros 0, "Time de 3 Segundos", "SGerarContrato"
       Sleep 3000
   
       S_RegistraLogErros 0, "Carregando View do Relatório...", "SGerarContrato"
       Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(FlagPatrimonio, "rptContrato.rpt", "rptContratoSemPatrimonio.rpt"))

       S_RegistraLogErros 0, "Carregando DataBase...", "SGerarContrato"
       Set pCrystalDatabase = pCrystalReport.Database
       Set pCrystalDatabaseTables = pCrystalDatabase.Tables

       S_RegistraLogErros 0, "S_ImpPreview...", "SGerarContrato"
       S_ImpPreview

       S_RegistraLogErros 0, "Verificando localização da base de dados...", "SGerarContrato"
       For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
           pCrystalDatabaseTable.Location = IniPathDataBase
       Next
       If FlagContratoComSubRelatorio Then
             Set pCrystalSubReport = pCrystalReport.OpenSubreport("Equipamentos")
             For Each pCrystalDatabaseTable In pCrystalSubReport.Database.Tables
                 pCrystalDatabaseTable.Location = IniPathDataBase
             Next
             
             Set pCrystalSubReport = pCrystalReport.OpenSubreport("Contrato_Acessorios")
             For Each pCrystalDatabaseTable In pCrystalSubReport.Database.Tables
                 pCrystalDatabaseTable.Location = IniPathDataBase
             Next
       End If
       S_RegistraLogErros 0, "RecordSelectionFormula", "SGerarContrato"
       pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                               " and {Vendas_Orcamentos.ID_Orcamento} = " & IDOrcamento
                                             
       S_RegistraLogErros 0, "CRViewerRelatorios", "SGerarContrato"
       With ToolsIimpression
          .CRViewerRelatorios.ReportSource = pCrystalReport
          S_RegistraLogErros 0, "ToolsIimpression.CRViewerRelatorios.ViewReport", "SGerarContrato"
         .CRViewerRelatorios.ViewReport
       End With
     
       Set pCrystalReport = Nothing
       Set pCrystalDatabase = Nothing
       Set pCrystalDatabaseTables = Nothing
       Set pCrystalSubReport = Nothing
       S_EndOFMessage
       Exit Sub
      
errGerarContrato:
         S_ErroBox "Erro ao gerar o Contrato, verifique as informações. Salve o Pedido novamente e clique para gerar o Contrato", _
                   "Gravar Pedido novamente e Gerar Contrato.", _
                   "Validação de Campo..."
End Sub

Public Sub SImprimirTermoEntrega(IDOrcamento As Long, TermoEntrega As Boolean)
On Error Resume Next
        CnnConexao.Execute "Delete * from Temp_Relatorio"
        Rem *** CARREGANDO ITENS DE EQUIPAMENTOS ***
        FtoCarregaEquipamentos IDOrcamento
        Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
        FtoCarregaAcessorios IDOrcamento
         
         Sleep 3000

         S_Message "Carregando View do Relatório..."
         Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(TermoEntrega, "rptTermoEntrega.rpt", "rptTermoRetira.rpt"))

         Set pCrystalDatabase = pCrystalReport.Database
         Set pCrystalDatabaseTables = pCrystalDatabase.Tables

         S_Message "Parametros redefinidos pelo sistema..."
         S_ImpPreview

         S_Message "Verificando localização da base de dados..."
         For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
             pCrystalDatabaseTable.Location = IniPathDataBase
         Next
         pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                 " and {Vendas_Orcamentos.ID_Orcamento} = " & IDOrcamento
        
         ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
         ToolsIimpression.CRViewerRelatorios.ViewReport
         
         Set pCrystalReport = Nothing
         Set pCrystalDatabase = Nothing
         Set pCrystalDatabaseTables = Nothing
         Set pCrystalSubReport = Nothing
         
         S_EndOFMessage

End Sub

Public Sub SImprimirComprovante(IDOrcamento As Long)

On Error Resume Next
         CnnConexao.Execute "Delete * from Temp_Relatorio"
         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         FtoCarregaEquipamentos IDOrcamento

         Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
         FtoCarregaAcessorios IDOrcamento
         
        Sleep 3000
        
        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptComprovanteEncerramento.rpt")
        Set pCrystalDatabase = pCrystalReport.Database
        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

        S_ImpPreview

        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
            pCrystalDatabaseTable.Location = IniPathDataBase
        Next
        pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                " and {Vendas_Orcamentos.ID_Orcamento} = " & IDOrcamento
        ToolsIimpression.CRViewerRelatorios.Refresh
        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
        ToolsIimpression.CRViewerRelatorios.ViewReport
        
        Set pCrystalReport = Nothing
        Set pCrystalDatabase = Nothing
        Set pCrystalDatabaseTables = Nothing
        Set pCrystalSubReport = Nothing
      S_EndOFMessage

End Sub

Public Sub SImprimirOrdemServico(IDOrcamento As Long)
On Error GoTo ErrorGerarOrdemServico
       
         
       Sleep 3000
        

        S_Message "Carregando View do Relatório..."
        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptOrdemServico.rpt")

        Set pCrystalDatabase = pCrystalReport.Database
        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

        S_Message "Parametros redefinidos pelo sistema..."
        S_ImpPreview

        S_Message "Verificando localização da base de dados..."
        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
            pCrystalDatabaseTable.Location = IniPathDataBase
        Next
        pCrystalReport.RecordSelectionFormula = "{Eventos_OrdemServico.FlagExclusao}=False " & _
                                                " and {Eventos_OrdemServico.ID_OrdemServico} = " & IDOrcamento & _
                                                " and {Eventos_OrdemServicoItens.ID_OrdemServico} = " & IDOrcamento
        ToolsIimpression.CRViewerRelatorios.Refresh
        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
        ToolsIimpression.CRViewerRelatorios.ViewReport
        
        Set pCrystalReport = Nothing
        Set pCrystalDatabase = Nothing
        Set pCrystalDatabaseTables = Nothing
        Set pCrystalSubReport = Nothing
     
      
ErrorGerarOrdemServico:
      S_EndOFMessage
End Sub



