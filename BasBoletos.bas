Attribute VB_Name = "BasBoletos"


Public Function ReadUTF8File(sFile) As String
    
    Const ForReading = 1
    Dim sPrefix

    With CreateObject("Scripting.FileSystemObject")
        sPrefix = .OpenTextFile(sFile, ForReading, False, False).Read(3)
    End With
    If Left(sPrefix, 3) <> Chr(&HEF) & Chr(&HBB) & Chr(&HBF) Then
        With CreateObject("Scripting.FileSystemObject")
            pvReadFile = .OpenTextFile(sFile, ForReading, False, Left(sPrefix, 2) = Chr(&HFF) & Chr(&HFE)).ReadAll()
            ReadUTF8File = pvReadFile
        End With
    Else
        With CreateObject("ADODB.Stream")
            .Open
            If Left(sPrefix, 2) = Chr(&HFF) & Chr(&HFE) Then
                .Charset = "Unicode"
            ElseIf Left(sPrefix, 3) = Chr(&HEF) & Chr(&HBB) & Chr(&HBF) Then
                .Charset = "UTF-8"
            Else
                .Charset = "_autodetect"
            End If
            .LoadFromFile sFile
            pvReadFile = .ReadText
            ReadUTF8File = pvReadFile
        End With
    End If
End Function

Public Sub btnCadastrarCedente_Click()
 Dim CadastrarList As BoletoX.spdRetCadastrarCedente
 Dim strRetorno As String

 Set CadastrarList = FBoletoX.CadastrarCedente(txtTx2.Text)

 strRetorno = ".:: CADASTRAR CEDENTE ::."
 strRetorno = strRetorno & vbNewLine & "Mensagem : " & CadastrarList.Mensagem
 strRetorno = strRetorno & vbNewLine & "Status : " & CadastrarList.status
 strRetorno = strRetorno & vbNewLine & "Erro de Conexão: " & CadastrarList.ErroConexao
 strRetorno = strRetorno & vbNewLine


  If (CadastrarList.status = "SUCESSO") Then


    strRetorno = strRetorno & "CedenteRazaoSocial : " & CadastrarList.RazaoSocial & vbNewLine
    strRetorno = strRetorno & "CedenteNomeFantasia : " & CadastrarList.NomeFantasia & vbNewLine
    strRetorno = strRetorno & "Situacao : " & CadastrarList.Situacao & vbNewLine
    strRetorno = strRetorno & "Token : " & CadastrarList.token & vbNewLine
    strRetorno = strRetorno & "IdCedente : " & CadastrarList.IdCedente & vbNewLine

    End If
End Sub

Public Sub btnCadastrarConta_Click()
    Dim CadastrarContaList As BoletoX.spdRetCadastrarConta
    Dim strRetorno As String

    Set CadastrarContaList = FBoletoX.CadastrarConta(txtTx2.Text)

 strRetorno = ".:: CADASTRAR CONTA ::."
 strRetorno = strRetorno & vbNewLine & "Mensagem : " & CadastrarContaList.Mensagem
 strRetorno = strRetorno & vbNewLine & "Status : " & CadastrarContaList.status
 strRetorno = strRetorno & vbNewLine & "Erro de Conexão: " & CadastrarContaList.ErroConexao
 strRetorno = strRetorno & vbNewLine


  If (CadastrarContaList.status = "SUCESSO") Then


    strRetorno = strRetorno & "Id Conta: " & CadastrarContaList.IdConta & vbNewLine
    strRetorno = strRetorno & "Código Banco: " & CadastrarContaList.CodigoBanco & vbNewLine
    strRetorno = strRetorno & "Agência: " & CadastrarContaList.Agencia & vbNewLine
    strRetorno = strRetorno & "AgênciaDV: " & CadastrarContaList.AgenciaDV & vbNewLine
    strRetorno = strRetorno & "Conta: " & CadastrarContaList.conta & vbNewLine
    strRetorno = strRetorno & "Conta DV: " & CadastrarContaList.ContaDV & vbNewLine
    strRetorno = strRetorno & "Tipo Conta: " & CadastrarContaList.TipoConta & vbNewLine
    strRetorno = strRetorno & "Código Beneficiário: " & CadastrarContaList.CodigoBeneficiario & vbNewLine
    strRetorno = strRetorno & "Código Empresa: " & CadastrarContaList.CodigoEmpresa & vbNewLine

    End If
End Sub

Public Sub btnCadastrarConvenio_Click()
    Dim CadastrarConvenioList As BoletoX.spdRetCadastrarConvenio
    Dim strRetorno As String
    
    Set CadastrarConvenioList = FBoletoX.CadastrarConvenio(txtTx2.Text)

 strRetorno = ".:: CADASTRAR CONVENIO ::."
 strRetorno = strRetorno & vbNewLine & "Mensagem : " & CadastrarConvenioList.Mensagem
 strRetorno = strRetorno & vbNewLine & "Status : " & CadastrarConvenioList.status
 strRetorno = strRetorno & vbNewLine & "Erro de Conexão: " & CadastrarConvenioList.ErroConexao
 strRetorno = strRetorno & vbNewLine


  If (CadastrarConvenioList.status = "SUCESSO") Then


    strRetorno = strRetorno & "Id Convênio: " & CadastrarConvenioList.IdConvenio & vbNewLine
    strRetorno = strRetorno & "Número Convênio: " & CadastrarConvenioList.NumeroConvenio & vbNewLine
    strRetorno = strRetorno & "Descrição: " & CadastrarConvenioList.DescricaoConvenio & vbNewLine
    strRetorno = strRetorno & "Carteira: " & CadastrarConvenioList.Carteira & vbNewLine
    strRetorno = strRetorno & "Espécie: " & CadastrarConvenioList.Especie & vbNewLine
    strRetorno = strRetorno & "Padrão CNAB: " & CadastrarConvenioList.PadraoCNAB & vbNewLine
    strRetorno = strRetorno & "Utiliza VAN: " & CadastrarConvenioList.UtilizaVan & vbNewLine
    strRetorno = strRetorno & "Número Remessa: " & CadastrarConvenioList.NumeroRemessa & vbNewLine
    strRetorno = strRetorno & "Reiniciar Número Remessa: " & CadastrarConvenioList.ReiniciarDiariamente & vbNewLine

    End If
End Sub

Public Sub btnConsultaEmailLote_Click()
Dim RespostaEmailLote As spdRetConsultarEmailLote
Dim strRetorno As String
Set RespostaEmailLote = FBoletoX.ConsultarEmailLote(edtProtocoloEmailLote.Text)

strRetorno = strRetorno & vbNewLine
strRetorno = ".:: Consulta de E-mails em Lote ::."
strRetorno = strRetorno & vbNewLine & " Mensagem : " & RespostaEmailLote.Mensagem
strRetorno = strRetorno & vbNewLine & " Status : " & RespostaEmailLote.status
strRetorno = strRetorno & vbNewLine & " Situação : " & RespostaEmailLote.Situacao

If (RespostaEmailLote.ErroConexao <> "") Then
    strRetorno = strRetorno & "Erro Conexão: " + RespostaEmailLote.ErroConexao

End If

End Sub

Public Sub btnEnviarEmailLote_Click()
Dim EnviarLoteResposta As spdRetEnvioEmailLote
Dim strRetorno As String
strRetorno = ""

Set EnviarLoteResposta = FBoletoX.EnviarEmailLote(txtTx2.Text)

strRetorno = ".:: Enviar E-mail Lote ::."
strRetorno = strRetorno & vbNewLine & " Mensagem : " & EnviarLoteResposta.Mensagem
strRetorno = strRetorno & vbNewLine & " Status : " & EnviarLoteResposta.status
strRetorno = strRetorno & vbNewLine & "Protocolo : " & EnviarLoteResposta.Protocolo

edtProtocoloEmailLote.Text = EnviarLoteResposta.Protocolo

If (EnviarLoteResposta.status = "ERRO") Then
    strRetorno = strRetorno & "ErroClasse: " & EnviarLoteResposta.ErroClasse
End If

If (EnviarLoteResposta.ErroConexao <> "") Then
    strRetorno = strRetorno & "Erro Classe: " + EnviarLoteResposta.ErroClasse

End If

strRetorno = strRetorno & vbNewLine

End Sub

Public Sub cmdConsultarBoleto_Click()
Dim ConsultarList As BoletoX.spdRetConsultarLista
Dim ConsultarItem As BoletoX.spdRetConsultarTituloItem
Dim strRetorno As String
 Set ConsultarList = FBoletoX.Consultar(txtIdIntegracao.Text)

  strRetorno = ".:: Consultar Título ::."
  strRetorno = strRetorno & vbNewLine & "Mensagem : " & ConsultarList.Mensagem
  strRetorno = strRetorno & vbNewLine & "Status : " & ConsultarList.status
  strRetorno = strRetorno & vbNewLine


  Do While ConsultarList.Count <> 0

     For i = 0 To ConsultarList.Count - 1
        Set ConsultarItem = ConsultarList.Item(i)
        strRetorno = strRetorno & "ITEM: " & Str((i + 1)) & vbNewLine
        strRetorno = strRetorno & "IdIntegracao: " & ConsultarItem.IDIntegracao & vbNewLine
        strRetorno = strRetorno & "Situacao: " + ConsultarItem.Situacao & vbNewLine
        strRetorno = strRetorno & "Motivo: " + ConsultarItem.Motivo & vbNewLine
        strRetorno = strRetorno & vbNewLine

        strRetorno = strRetorno & "CEDENTE:" & vbNewLine
        strRetorno = strRetorno & "Agencia: " + ConsultarItem.CedenteAgencia & vbNewLine
        strRetorno = strRetorno & "AgenciaDV: " + ConsultarItem.CedenteAgenciaDV & vbNewLine
        strRetorno = strRetorno & "Código Banco: " + ConsultarItem.CedenteCodigoBanco & vbNewLine
        strRetorno = strRetorno & "Carteira: " + ConsultarItem.CedenteCarteira & vbNewLine
        strRetorno = strRetorno & "Conta: " + ConsultarItem.CedenteCarteira & vbNewLine
        strRetorno = strRetorno & "Numero Convênio: " + ConsultarItem.CedenteNumeroConvenio & vbNewLine
        strRetorno = strRetorno & vbNewLine

        strRetorno = strRetorno & "SACADO:" & vbNewLine
        strRetorno = strRetorno & "CPFCNPJ: " + ConsultarItem.SacadoCPFCNPJ & vbNewLine
        strRetorno = strRetorno & "Nome: " + ConsultarItem.SacadoNome & vbNewLine
        strRetorno = strRetorno & "Telefone: " + ConsultarItem.SacadoTelefone & vbNewLine
        strRetorno = strRetorno & "Email: " + ConsultarItem.SacadoEmail & vbNewLine
        strRetorno = strRetorno & "Endereço Número: " + ConsultarItem.SacadoEnderecoNumero & vbNewLine
        strRetorno = strRetorno & "Endereço Bairro: " + ConsultarItem.SacadoEnderecoBairro & vbNewLine
        strRetorno = strRetorno & "Endereço CEP: " + ConsultarItem.SacadoEnderecoCEP & vbNewLine
        strRetorno = strRetorno & "Endereço Cidade: " + ConsultarItem.SacadoEnderecoCidade & vbNewLine
        strRetorno = strRetorno & "Endereço Complemento: " + ConsultarItem.SacadoEnderecoComplemento & vbNewLine
        strRetorno = strRetorno & "Endereço Logradouro: " + ConsultarItem.SacadoEnderecoLogradouro & vbNewLine
        strRetorno = strRetorno & "Endereço País: " + ConsultarItem.SacadoEnderecoPais & vbNewLine
        strRetorno = strRetorno & "Endereço UF: " + ConsultarItem.SacadoEnderecoUF & vbNewLine
        strRetorno = strRetorno & vbNewLine

        strRetorno = strRetorno & "TÍTULO:" & vbNewLine
        strRetorno = strRetorno & "Número Documento: " + ConsultarItem.TituloNumeroDocumento & vbNewLine
        strRetorno = strRetorno & "Origem Documento: " + ConsultarItem.TituloOrigemDocumento & vbNewLine
        strRetorno = strRetorno & "Nosso Número: " + ConsultarItem.TituloNossoNumero & vbNewLine
        strRetorno = strRetorno & "Data Emissão: " + ConsultarItem.TituloDataEmissao & vbNewLine
        strRetorno = strRetorno & "Data Vencimento: " + ConsultarItem.TituloDataVencimento & vbNewLine
        strRetorno = strRetorno & "Data Desconto: " + CStr(ConsultarItem.TituloDataDesconto) & vbNewLine
        strRetorno = strRetorno & "Valor Desconto: " + CStr(ConsultarItem.TituloValorDesconto) & vbNewLine
        strRetorno = strRetorno & "Valor Juros: " + CStr(ConsultarItem.TituloValorJuros) & vbNewLine
        strRetorno = strRetorno & "Prazo Protesto: " + ConsultarItem.TituloPrazoProtesto & vbNewLine
        strRetorno = strRetorno & "Mensagem 1: " + ConsultarItem.TituloMensagem01 & vbNewLine
        strRetorno = strRetorno & "Mensagem 2: " + ConsultarItem.TituloMensagem02 & vbNewLine
        strRetorno = strRetorno & "Mensagem 3: " + ConsultarItem.TituloMensagem03 & vbNewLine
        strRetorno = strRetorno & "Valor: " + CStr(ConsultarItem.TituloValor) & vbNewLine
        strRetorno = strRetorno & "Data Crédito: " + ConsultarItem.PagamentoDataCredito & vbNewLine
        strRetorno = strRetorno & "Título Pago: " + CStr(ConsultarItem.PagamentoRealizado) & vbNewLine
        strRetorno = strRetorno & "Valor Crédito: " + CStr(ConsultarItem.PagamentoValorCredito) & vbNewLine
        strRetorno = strRetorno & "Valor Outros Acréscimos: " + CStr(ConsultarItem.TituloValorOutrosAcrescimos) & vbNewLine
        strRetorno = strRetorno & "Valor Pago: " + CStr(ConsultarItem.PagamentoValorPago) & vbNewLine
        strRetorno = strRetorno & "Valor Taxa Cobrança: " + CStr(ConsultarItem.PagamentoValorTaxaCobranca) & vbNewLine
        strRetorno = strRetorno & "Valor Abatimento: " + CStr(ConsultarItem.TituloValorAbatimento) & vbNewLine
        strRetorno = strRetorno & "Valor Outras Despesas: " + CStr(ConsultarItem.PagamentoValorOutrasDespesas) & vbNewLine
        strRetorno = strRetorno & "Valor IOF: " + CStr(ConsultarItem.PagamentoValorIOF) & vbNewLine
        strRetorno = strRetorno & "Data Pagamento: " + ConsultarItem.PagamentoData & vbNewLine
        strRetorno = strRetorno & "Valor Outros Créditos: " + CStr(ConsultarItem.PagamentoValorOutrosCreditos) & vbNewLine
        strRetorno = strRetorno & "Pagamento Valor Desconto: " + CStr(ConsultarItem.PagamentoValorDesconto) & vbNewLine
        strRetorno = strRetorno & "Pagamento Valor Acréscimos: " + CStr(ConsultarItem.PagamentoValorAcrescimos) & vbNewLine
        strRetorno = strRetorno & "Pagamento Valor Abatimento: " + CStr(ConsultarItem.PagamentoValorAbatimento) & vbNewLine
        strRetorno = strRetorno & "Impressão Visualizada: " + CStr(ConsultarItem.ImpressaoVisualizada) & vbNewLine

        strRetorno = strRetorno & "OCORRÊNCIAS:" & vbNewLine
        strRetorno = strRetorno & vbNewLine

        strRetorno = strRetorno & vbNewLine

        If ConsultarItem.TituloOcorrencias.Count > 0 Then
            strRetorno = strRetorno & "OCORRÊNCIAS:" & vbNewLines

            For j = 0 To ConsultarItem.TituloOcorrencias.Count - 1
                strRetorno = strRetorno & "  Código: " & ConsultarItem.TituloOcorrencias.Item(j).Codigo 'Código da ocorrência
                strRetorno = strRetorno & " - " & ConsultarItem.TituloOcorrencias.Item(j).Mensagem & vbNewLine  'Mensagem de ocorrência
            Next j

            strRetorno = strRetorno & vbNewLine

        End If

      Next i

      ConsultarList.PaginaSeguinte

  Loop
End Sub
Public Sub cbbConsultarProtocoloRemessaAlteracao_Click()
Dim RetornoConsultarAlteracao As BoletoX.spdRetConsultarRemessaAlteracaoLista
Dim RetornoConsultarAlteracaoItem As BoletoX.spdRetConsultarRemessaAlteracaoItem
Dim strRetorno As String

Set RetornoConsultarAlteracao = FBoletoX.ConsultarRemessaAlteracao(cmdConsultarProtocoloRemessaAlteracao)

strRetorno = ".:: CONSULTA ALTERAÇÃO ::."

strRetorno = strRetorno & vbNewLine & "Mensagem: " + RetornoConsultarAlteracao.Mensagem
strRetorno = strRetorno & vbNewLine & "Status: " + RetornoConsultarAlteracao.status
strRetorno = strRetorno & vbNewLine & "Situaçao: " + RetornoConsultarAlteracao.Situacao

If RetornoConsultarAlteracao.ErroConexao <> "" Then
    'strRetorno = strRetorno("Erro Conexão: " + RetornoConsultarAlteracao.ErroConexao)
End If
If StrComp(RetornoConsultarAlteracao.status, "ERRO") Then
    strRetorno = ("ErroClasse: " + RetornoConsultarAlteracao.ErroClasse)

End If

strRetorno = ""

For i = 0 To RetornoConsultarAlteracao.Count - 1
Set RetornoConsultarAlteracaoItem = RetornoConsultarAlteracao.Item(i)
    strRetorno = strRetorno & " ITEM : " & CStr(i + 1) & vbNewLine
    strRetorno = strRetorno & " Remessa : " & RetornoConsultarAlteracaoItem.Remessa & vbNewLine
    strRetorno = strRetorno & " Banco : " & RetornoConsultarAlteracaoItem.Banco & vbNewLine
    strRetorno = strRetorno & " Conta : " & RetornoConsultarAlteracaoItem.conta & vbNewLine
    strRetorno = strRetorno & " Convênio : " & RetornoConsultarAlteracaoItem.Convenio & vbNewLine
    strRetorno = strRetorno & " Erro : " & RetornoConsultarAlteracaoItem.Erro & vbNewLine
    strRetorno = strRetorno & " ErroClasse : " & RetornoConsultarAlteracaoItem.ErroClasse & vbNewLine
Next i

For j = o To RetornoConsultarAlteracaoItem.Titulos.Count - 1
    strRetorno = strRetorno & " IdIntegracao " + CStr(j + 1) + ":" + RetornoConsultarAlteracaoItem.Titulos.Item(j)

Next j

strRetorno = ""
strRetorno = ""

End Sub

Public Sub cmdConsultarProtocoloRemessaAlteracao_Click()
Dim RetornoConsultarAlteracao As spdRetConsultarRemessaAlteracaoLista

Set RetornoConsultarAlteracao = FBoletoX.ConsultarRemessaAlteracao(txtProtocoloRetornoRemessaAlteracao.Text)

strRetorno = ""
strRetorno = " .:: CONSULTA ALTERAÇÃO .:: "
strRetorno = strRetorno & vbNewLine & " Mensagem : " & RetornoConsultarAlteracao.Mensagem
strRetorno = strRetorno & vbNewLine & " Status : " & RetornoConsultarAlteracao.status
strRetorno = strRetorno & vbNewLine & " Situação : " & RetornoConsultarAlteracao.Situacao

If (RetornoConsultarAlteracao.ErroConexao <> "") Then
    strRetorno = strRetorno & "ErroConexão: " & RetornoConsultarAlteracao.ErroConexao
End If


If StrComp(RetornoConsultarAlteracao.status, "ERRO") Then
    strRetorno = strRetorno & " ErroClasse: " & RetornoConsultarAlteracao.ErroClasse
End If

strRetorno = ""

For i = 0 To RetornoConsultarAlteracao.Count - 1

    strRetorno = strRetorno & " ITEM : " & CStr(i + 1) & vbNewLine
    strRetorno = strRetorno & " Remessa : " & RetornoConsultarAlteracao.Item(i).Remessa & vbNewLine
    strRetorno = strRetorno & " Banco : " & RetornoConsultarAlteracao.Item(i).Banco & vbNewLine
    strRetorno = strRetorno & " Convenio : " & RetornoConsultarAlteracao.Item(i).Convenio & vbNewLine
    strRetorno = strRetorno & " Erro : " & RetornoConsultarAlteracao.Item(i).Erro & vbNewLine
    strRetorno = strRetorno & " ErroClasse : " & RetornoConsultarAlteracao.Item(i).ErroClasse & vbNewLine


    For j = 0 To RetornoConsultarAlteracao.Item(i).Titulos.Count - 1
        strRetorno = strRetorno & " IdIntegracao " & CStr(j + 1) & ":" & RetornoConsultarAlteracao.Item(i).Titulos.Item(j) & vbNewLine

    Next j

    strRetorno = strRetorno & vbNewLine

Next i

End Sub

Public Sub cmdConsultarRemessaBaixada_Click()
Dim retornoConsultarBaixa As spdRetConsultarRemessaBaixaLista

Set retornoConsultarBaixa = FBoletoX.ConsultarRemessaBaixa(txtProtocoloRemessaBaixada.Text)

strRetorno = ""
strRetorno = " .:: CONSULTA BAIXA .:: " & vbNewLine
strRetorno = strRetorno & vbNewLine & " Mensagem : " & retornoConsultarBaixa.Mensagem & vbNewLine
strRetorno = strRetorno & vbNewLine & " Status : " & retornoConsultarBaixa.status & vbNewLine
strRetorno = strRetorno & vbNewLine & " Situação : " & retornoConsultarBaixa.Situacao & vbNewLine

If (retornoConsultarBaixa.ErroConexao <> "") Then
    strRetorno = strRetorno & "ErroConexão: " & retornoConsultarBaixa.ErroConexao & vbNewLine
End If


If StrComp(retornoConsultarBaixa.status, "ERRO") Then
    strRetorno = strRetorno & " ErroClasse: " & retornoConsultarBaixa.ErroClasse & vbNewLine
End If

strRetorno = ""

For i = 0 To retornoConsultarBaixa.Count - 1

    strRetorno = strRetorno & " ITEM : " & CStr(i + 1) & vbNewLine
    strRetorno = strRetorno & " Remessa : " & retornoConsultarBaixa.Item(i).Remessa & vbNewLine
    strRetorno = strRetorno & " Banco : " & retornoConsultarBaixa.Item(i).Banco & vbNewLine
    strRetorno = strRetorno & " Convenio : " & retornoConsultarBaixa.Item(i).Convenio & vbNewLine
    strRetorno = strRetorno & " Erro : " & retornoConsultarBaixa.Item(i).Erro & vbNewLine
    strRetorno = strRetorno & " ErroClasse : " & retornoConsultarBaixa.Item(i).ErroClasse & vbNewLine


    For j = 0 To retornoConsultarBaixa.Item(i).Titulos.Count - 1
        strRetorno = strRetorno & " IdIntegracao " & CStr(j + 1) & ":" & retornoConsultarBaixa.Item(i).Titulos.Item(j) & vbNewLine
    Next j

    strRetorno = strRetorno & vbNewLine

Next i


End Sub

Public Sub cmdConsultarRetornoProcessamento_Click()
  Dim retornoConsultaProcessamento As BoletoX.spdRetConsultarRetornoProcessamento
  Dim retornoConsultaProcessamentoItem As BoletoX.spdRetConsultarRetornoProcessamentoItem
  Dim retornoConsultaProcessamentoItemNaoConciliado As BoletoX.spdRetConsultarRetornoProcessamentoItemNaoConciliado

  Set retornoConsultaProcessamento = FBoletoX.ConsultaRetornoProcessamento(txtProtocolo)

  strRetorno = ".:: CONSULTA RETORNO PROCESSAMENTO ::."
  strRetorno = strRetorno & vbNewLine & "Mensagem : " & retornoConsultaProcessamento.Mensagem
  strRetorno = strRetorno & vbNewLine & "Status : " & retornoConsultaProcessamento.status
  strRetorno = strRetorno & vbNewLine & "Situação : " & retornoConsultaProcessamento.Situacao
  strRetorno = strRetorno & vbNewLine

  If (retornoConsultaProcessamento.ErroConexao <> "") Then
    strRetorno = strRetorno & "Erro Conexão: " & retornoConsultaProcessamento.ErroConexao
  End If
  If retornoConsultaProcessamento.status = "ERRO" Then
    strRetorno = strRetorno & "Erro Classe: " & retornoConsultaProcessamento.ErroClasse
  End If
  For i = 0 To retornoConsultaProcessamento.Count - 1
    Set retornoConsultaProcessamentoItem = retornoConsultaProcessamento.Titulos(i)
    strRetorno = strRetorno & "Titulo : " & CStr(i + 1) & vbNewLine
    strRetorno = strRetorno & "IdIntegracao : " & retornoConsultaProcessamentoItem.IDIntegracao & vbNewLine
    strRetorno = strRetorno & vbNewLine
  Next i

  For i = 0 To retornoConsultaProcessamento.CountTitulosNaoConciliados - 1
    Set retornoConsultaProcessamentoItemNaoConciliado = retornoConsultaProcessamento.TitulosNaoConciliados(i)
    strRetorno = strRetorno & " TITULO NÃO CONCILIADO: " & CStr(i + 1) & vbNewLine
    strRetorno = strRetorno & " Codigo Movimento: " & retornoConsultaProcessamentoItemNaoConciliado.CodigoMovimento & vbNewLine
    strRetorno = strRetorno & " Nosso Número: " & retornoConsultaProcessamentoItemNaoConciliado.TituloNossoNumero & vbNewLine
    strRetorno = strRetorno & " Nosso Número Original: " & retornoConsultaProcessamentoItemNaoConciliado.TituloNossoNumeroOriginal & vbNewLine
    strRetorno = strRetorno & " Data Vencimento: " & retornoConsultaProcessamentoItemNaoConciliado.TituloDataVencimento & vbNewLine
    strRetorno = strRetorno & " Valor Pago: " & CStr(retornoConsultaProcessamentoItemNaoConciliado.PagamentoValorPago & vbNewLine)
    strRetorno = strRetorno & " Valor Crédito: " & CStr(retornoConsultaProcessamentoItemNaoConciliado.PagamentoValorCredito & vbNewLine)
    strRetorno = strRetorno & " Valor Taxa Cobrança: " & CStr(retornoConsultaProcessamentoItemNaoConciliado.PagamentoValorTaxaCobranca & vbNewLine)
    strRetorno = strRetorno & " Valor Acrescimos: " & CStr(retornoConsultaProcessamentoItemNaoConciliado.PagamentoValorAcrescimos & vbNewLine)
    strRetorno = strRetorno & " Data Pagamento: " & retornoConsultaProcessamentoItemNaoConciliado.PagamentoData & vbNewLine
    strRetorno = strRetorno & " Data Crédito: " & retornoConsultaProcessamentoItemNaoConciliado.PagamentoDataCredito & vbNewLine
    strRetorno = strRetorno & " Titulo Pago: " & CStr(retornoConsultaProcessamentoItemNaoConciliado.PagamentoRealizado & vbNewLine)
    strRetorno = strRetorno & vbNewLine
   For j = 0 To retornoConsultaProcessamentoItemNaoConciliado.CountOcorrencias - 1
     strRetorno = strRetorno & "Ocorrência " & CStr(j + 1) & ": " & retornoConsultaProcessamentoItemNaoConciliado.Ocorrencias(j)
     strRetorno = strRetorno & vbNewLine
     strRetorno = strRetorno & vbNewLine
   Next j
   For j = 0 To retornoConsultaProcessamentoItemNaoConciliado.CountCodigosOcorrencias - 1
     strRetorno = strRetorno & "Código Ocorrência: " & CStr(j + 1) & ": " & retornoConsultaProcessamentoItemNaoConciliado.CodigosOcorrencias(j)
     strRetorno = strRetorno & vbNewLine
     strRetorno = strRetorno & vbNewLine
   Next j
   Next i
End Sub

Public Sub cmdDescartarBoletos_Click()
Dim DescarteList As BoletoX.spdRetDescartarLista
  Dim DescarteItem As BoletoX.spdRetDescartarTituloItem

  Set DescarteList = FBoletoX.Descartar(txtIdIntegracao.Text)

  strRetorno = ""
  strRetorno = strRetorno & ".:: Descartar ::." & vbNewLine
  strRetorno = strRetorno & "Mensagem: " & DescarteList.Mensagem & vbNewLine
  strRetorno = strRetorno & "Status: " & DescarteList.status & vbNewLine

  If (DescarteList.status = "ERRO") Then
    strRetorno = strRetorno & "ErroClasse: " & DescarteList.ErroClasse
  End If

  For i = 0 To DescarteList.Count - 1
    Set DescarteItem = DescarteList.Item(i)
    strRetorno = strRetorno & "Item: " & (i + 1) & vbNewLine
    strRetorno = strRetorno & "IdIntegracao: " & DescarteItem.IDIntegracao & vbNewLine
    strRetorno = strRetorno & "Erro: " & DescarteItem.Erro & vbNewLine
    strRetorno = strRetorno & "ErroClasse: " & DescarteItem.ErroClasse & vbNewLine
  Next i
End Sub

Public Sub EnviarEmail()
Dim Retorno As BoletoX.spdRetEnvioEmail

  txtTx2.Text = "INCLUIREMAIL" & vbNewLine
  txtTx2.Text = txtTx2.Text & vbNewLine
  txtTx2.Text = txtTx2.Text & "IdIntegracao= " & txtIdIntegracao & vbNewLine
  txtTx2.Text = txtTx2.Text & "EmailNomeRemetente=Nome do Remetente" & vbNewLine
  txtTx2.Text = txtTx2.Text & "EmailRemetente=naoresponda@minhaempresa.com.br" & vbNewLine
  txtTx2.Text = txtTx2.Text & "EmailAssunto=Boleto para pagamento" & vbNewLine
  txtTx2.Text = txtTx2.Text & "EmailMensagem=Prezado cliente, segue link para visualização e pagamento do boleto:|${linkBoleto}|Considere não imprimir este email." & vbNewLine
  txtTx2.Text = txtTx2.Text & "EmailDestinatario=pedro.souza@tecnospeed.com.br" & vbNewLine
  txtTx2.Text = txtTx2.Text & vbNewLine
  txtTx2.Text = txtTx2.Text & "SALVAREMAIL" & vbNewLine


  Set Retorno = FBoletoX.EnviarEmail(txtTx2.Text)

  strRetorno = ".: E-MAIL BOLETO ::."
  strRetorno = strRetorno & vbNewLine & "Mensagem : " & Retorno.Mensagem
  strRetorno = strRetorno & vbNewLine & "Status : " & Retorno.status
  strRetorno = strRetorno & vbNewLine
End Sub

Public Sub cmdGerarBaixa_Click()
Dim GerarResposta As spdRetGerarRemessaBaixa

Set GerarResposta = FBoletoX.GerarRemessaBaixa(txtIdIntegracao.Text)


If GerarResposta.Protocolo <> Empty Then
    edtProtocoloEmailLote.Text = GerarResposta.Protocolo

  strRetorno = ".:: GERAR BAIXA ::."
  strRetorno = strRetorno & vbNewLine & " Mensagem : " & GerarResposta.Mensagem & vbNewLine
  strRetorno = strRetorno & vbNewLine & " Status : " & GerarResposta.status & vbNewLine
  strRetorno = strRetorno & vbNewLine & " Protocolo : " & GerarResposta.Protocolo & vbNewLine
End If

If StrComp(GerarResposta.status, "ERRO") Then
    strRetorno = strRetorno & " ErroClasse: " & GerarResposta.ErroClasse & vbNewLine

End If

txtProtocoloRemessaBaixada.Text = GerarResposta.Protocolo


End Sub



Public Sub cmdImprimir_Click()
Dim Retorno As BoletoX.spdRetImprimir

  Set Retorno = FBoletoX.Imprimir(txtIntegraoImpressao.Text, "")

  strRetorno = "### IMPRIMIR BOLETO ###"
  strRetorno = strRetorno & vbNewLine & "Mensagem : " & Retorno.Mensagem
  strRetorno = strRetorno & vbNewLine & "Status : " & Retorno.status
  strRetorno = strRetorno & vbNewLine
End Sub


Public Sub IncluirBoleto(txt2 As String)
  
  CarregaConfiguracao
  
  
  Dim strEntrada As String
  'strEntrada = txt2   'DadosBoleto()
  
  Dim Retorno As BoletoX.spdRetIncluirLista
  Set Retorno = FBoletoX.Incluir(txt2)
  Dim listaIdsIntegracao As String
  Dim strRetorno As String
  Dim i As Integer

  strRetorno = ".:: INCLUIR BOLETO ::."
  strRetorno = strRetorno & vbNewLine & "Mensagem : " & Retorno.Mensagem
  strRetorno = strRetorno & vbNewLine & "Status : " & Retorno.status
  strRetorno = strRetorno & vbNewLine

  For i = 0 To Retorno.Count - 1
    strRetorno = strRetorno & "Item : " & CStr(i + 1) & vbNewLine
    strRetorno = strRetorno & "Número Documento : " & Retorno.Item(i).NumeroDocumento & vbNewLine
    strRetorno = strRetorno & "Id Integração : " & Retorno.Item(i).IDIntegracao & vbNewLine
    strRetorno = strRetorno & "Situação : " & Retorno.Item(i).Situacao & vbNewLine
    strRetorno = strRetorno & "Nosso Número : " & Retorno.Item(i).NossoNumero & vbNewLine
    strRetorno = strRetorno & "Banco : " & Retorno.Item(i).Banco & vbNewLine
    strRetorno = strRetorno & "Conta : " & Retorno.Item(i).conta & vbNewLine
    strRetorno = strRetorno & "Convênio : " & Retorno.Item(i).Convenio & vbNewLine
    strRetorno = strRetorno & "Erro : " & Retorno.Item(i).Erro & vbNewLine

    If i = 0 Then
       listaIdsIntegracao = Retorno.Item(i).IDIntegracao
    Else
       listaIdsIntegracao = listaIdsIntegracao & "," & Retorno.Item(i).IDIntegracao
    End If

    'txtIdIntegracao.Text = listaIdsIntegracao

  Next i

End Sub


Public Sub CarregaConfiguracao()
      Set FBoletoX = New BoletoX.spdBoletoX
  'FBoletoX.Config.url = "http://homologacao.cobrancabancaria.tecnospeed.com.br"

 ' If opHomologacao = True Then
 '    FBoletoX.Config.url = "http://homologacao.cobrancabancaria.tecnospeed.com.br"
 '    strRetorno = "Selecionado o ambiente de Homologação"
 ' Else
     FBoletoX.Config.url = "http://cobrancabancaria.tecnospeed.com.br"
     'FBoletoX.Config.url = "https://webhook.site/d9fb15ed-b1e8-4b61-85f7-1ade26d4278a"
     'FBoletoX.Config.url = "https://webhook.site/a6ca49bd-5ed3-4835-ad50-80229ee5c359"
     strRetorno = "Selecionado o ambiente de Produção"
 ' End If
  FBoletoX.Config.SalvarLogs = True
  FBoletoX.ConfigurarSoftwareHouse F_OnlyNumbers(CNPJSoftwareHouse), TokenSoftwareHouse
  FBoletoX.Config.CedenteCpfCnpj = F_OnlyNumbers(EmpresaCNPJ)
End Sub

'Public Sub SalvarBoletoPDF(IntegracaoImpressao As String)
'Dim SalvarPDF As BoletoX.spdRetSalvarPDF
'   Set SalvarPDF = FBoletoX.SalvarPDF(IntegracaoImpressao, App.Path & "\Boletos\Boleto.pdf")
'  Set SalvarPDF = FBoletoX.SalvarPDF(IntegracaoImpressao, "C:\Temp\teste.pdf")
'
'  EventosBoletos.txtRetorno.Text = "### SALVAR PDF ###"
'  EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine & "Mensagem : " & SalvarPDF.Mensagem
'  EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine & "Status : " & SalvarPDF.status
'  EventosBoletos.txtRetorno.Text = EventosBoletos.txtRetorno.Text & vbNewLine
'End Sub

Private Sub cmdSalvarPDFLote_Click()
Dim SalvarPDFLote As spdRetSalvarLoteImpressaoPDF

  strRetorno = ""
  txtTx2.Text = ""

  Set SalvarPDFLote = FBoletoX.SalvarLoteImpressaoPDF(txtProtocoloRetornoImpressaoLote.Text, "C:\Temp\teste.pdf")

  strRetorno = ".:: Consultar Protocolo Lote Impressão::."
  strRetorno = strRetorno & vbNewLine & "Mensagem : " & SalvarPDFLote.Mensagem
  strRetorno = strRetorno & vbNewLine & "Status : " & SalvarPDFLote.status

  If (SalvarPDFLote.status = "ERRO") Then
    strRetorno = strRetorno & "ErroClasse: " & SalvarPDFLote.ErroClasse
  End If

  strRetorno = strRetorno & vbNewLine

End Sub

Private Sub cmdSolicitarImpressaoLote_Click()
  Dim ImprimirLoteList As spdRetImprimirLote
  Dim TipoImpressao As String

  If cbbTipoImpressao.ListIndex = 0 Then
    TipoImpressao = "0"    'Impressão modo Normal
  ElseIf cbbTipoImpressao.ListIndex = 1 Then
    TipoImpressao = "1"    ' Impressão em modo Carne Duplo Paisagem
  ElseIf cbbTipoImpressao.ListIndex = 2 Then
    TipoImpressao = "2"    ' Impressão em modo Carne triplo
  ElseIf cbbTipoImpressao.ListIndex = 3 Then
    TipoImpressao = "3"    ' Impressão em modo Carne Duplo Retrato
  ElseIf cbbTipoImpressao.ListIndex = 4 Then
    TipoImpressao = "99"   ' Impressão Personalizada
  End If

  Set ImprimirLoteList = FBoletoX.ImprimirLote(txtIdIntegracao.Text, TipoImpressao)

  If (ImprimirLoteList.Protocolo <> "") Then
    txtProtocoloRetornoImpressaoLote.Text = ImprimirLoteList.Protocolo
  End If

  strRetorno = ""
  txtTx2.Text = ""

  strRetorno = ".:: Impressão em Lote::."
  strRetorno = strRetorno & vbNewLine & "Mensagem : " & ImprimirLoteList.Mensagem
  strRetorno = strRetorno & vbNewLine & "Status : " & ImprimirLoteList.status
  strRetorno = strRetorno & vbNewLine & "Protocolo : " & ImprimirLoteList.status


  If (ImprimirLoteList.status = "ERRO") Then
    strRetorno = strRetorno & vbNewLine & "ErroClasse : " & ImprimirLoteList.ErroClasse
  End If

  txtProtocoloRetornoImpressaoLote.Text = ImprimirLoteList.Protocolo

End Sub

Private Sub cmdUploadRet_Click()
Dim ProcessarRetornoList As BoletoX.spdRetProcessarRetorno

  cmdAbrirArqRet.ShowOpen
  If cmdAbrirArqRet.FileName <> "" Then
     txtTx2.Text = ReadUTF8File(cmdAbrirArqRet.FileName)
  End If

  Set ProcessarRetornoList = FBoletoX.ProcessarRetorno(txtTx2.Text)  'Envia o retorno

  strRetorno = "### UPLOAD RETORNO ###" & vbNewLine
  strRetorno = strRetorno & "Mensagem: " + ProcessarRetornoList.Mensagem & vbNewLine
  strRetorno = strRetorno & "Status: " + ProcessarRetornoList.status & vbNewLine
  strRetorno = strRetorno & "Protocolo: " + ProcessarRetornoList.Protocolo & vbNewLine

  txtProtocolo.Text = ProcessarRetornoList.Protocolo


End Sub

Private Sub Form_Initialize()
  Set FBoletoX = New BoletoX.spdBoletoX
  opHomologacao = False 'True
  opProducao = True 'False


End Sub


Public Function DadosBoleto()

       Dim strDadosBoleto As String
        txttxt2.Text = "INCLUIRBOLETO" & vbNewLine
       txttxt2.Text = txttxt2.Text & "CedenteContaNumero=86720" & vbNewLine
       txttxt2.Text = txttxt2.Text & "CedenteContaNumeroDV=9" & vbNewLine
        txttxt2.Text = txttxt2.Text & "CedenteConvenioNumero=2855518" & vbNewLine
        txttxt2.Text = txttxt2.Text & "CedenteContaCodigoBanco=1" & vbNewLine
        txttxt2.Text = txttxt2.Text & "TituloDocEspecie=1" & vbNewLine
        
        txttxt2.Text = txttxt2.Text & "SacadoEmail=sacado@teste.com.br" & vbNewLine
        txttxt2.Text = txttxt2.Text & "SacadoNome=VALERIO DE AGUIAR ZORZATO" & vbNewLine
        txttxt2.Text = txttxt2.Text & "SacadoCPFCNPJ=96050176876" & vbNewLine
        txttxt2.Text = txttxt2.Text & "SacadoEnderecoCEP=87020025" & vbNewLine
        txttxt2.Text = txttxt2.Text & "SacadoCelular=440000000" & vbNewLine
        txttxt2.Text = txttxt2.Text & "SacadoEnderecoNumero=716" & vbNewLine
        txttxt2.Text = txttxt2.Text & "SacadoEnderecoBairro=Jd Washington" & vbNewLine
        txttxt2.Text = txttxt2.Text & "SacadoEnderecoCidade=Maringa" & vbNewLine
        txttxt2.Text = txttxt2.Text & "SacadoEnderecoLogradouro=AV.BRASIL" & vbNewLine
        txttxt2.Text = txttxt2.Text & "SacadoEnderecoPais=BRASIL" & vbNewLine
        txttxt2.Text = txttxt2.Text & "SacadoEnderecoUF=PR" & vbNewLine
        txttxt2.Text = txttxt2.Text & "SacadoTelefone=4433333333" & vbNewLine
        
        txttxt2.Text = txttxt2.Text & "TituloNossoNumero=123456667789" & vbNewLine
        txttxt2.Text = txttxt2.Text & "TituloNumeroDocumento=5" & vbNewLine
        txttxt2.Text = txttxt2.Text & "TituloDataVencimento=06/03/2023" & vbNewLine
        txttxt2.Text = txttxt2.Text & "TituloDataEmissao=03/03/2023" & vbNewLine
        txttxt2.Text = txttxt2.Text & "TituloVariacaoCarteira=19" & vbNewLine
        txttxt2.Text = txttxt2.Text & "TituloValor=0,45" & vbNewLine
        
        txttxt2.Text = txttxt2.Text & "TituloMensagem01=Mensagem linha 1" & vbNewLine
        txttxt2.Text = txttxt2.Text & "TituloMensagem02=Mensagem linha 2" & vbNewLine
        txttxt2.Text = txttxt2.Text & "TituloMensagem03=Mensagem linha 3" & vbNewLine
        
        txttxt2.Text = txttxt2.Text & "TituloInformacoesAdicionais= " & vbNewLine
        txttxt2.Text = txttxt2.Text & "TituloInstrucoes=" & vbNewLine
        
        txttxt2.Text = txttxt2.Text & "SALVARBOLETO" & vbNewLine
        
        
 
End Function

