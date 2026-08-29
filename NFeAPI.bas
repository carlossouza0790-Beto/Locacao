Attribute VB_Name = "NFeAPI"
Private Declare Sub Sleep Lib "kernel32.dll" (ByVal dwMilliseconds As Long)
Public Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
'activate Microsoft XML, v6.0 in references

'Atributo privado da classe
Public Const token = "0a01bddd3047efd0ba2b828b290b166a"

Function enviaConteudoParaAPI(conteudo As String, url As String, tpConteudo As String) As String
On Error GoTo SAI
    Dim contentType As String
    
    If (tpConteudo = "txt") Then
        contentType = "text/plain;charset=utf-8"
    ElseIf (tpConteudo = "xml") Then
        contentType = "application/xml;charset=utf-8"
    Else
        contentType = "application/json;charset=utf-8"
    End If
    
    Dim Obj As MSXML2.ServerXMLHTTP60
    Set Obj = New MSXML2.ServerXMLHTTP60
    Obj.Open "POST", url
    Obj.setRequestHeader "Content-Type", contentType
    If Trim(token) <> "" Then
        Obj.setRequestHeader "X-AUTH-TOKEN", token
    End If
    Obj.send conteudo
    Dim resposta As String
    resposta = Obj.responseText
    
    Select Case Obj.status
        'Se o token não for enviado ou for inválido
        Case 401
            MsgBox ("Token não enviado ou inválido")
        'Se o token informado for inválido 403
        Case 403
            MsgBox ("Token sem permissão")
    End Select
    
    enviaConteudoParaAPI = resposta
    Exit Function
SAI:
  enviaConteudoParaAPI = "{" & """status"":""" & Err.Number & """," & """motivo"":""" & Err.Description & """" & "}"
End Function


'Esta função realiza o processo completo de emissão: envio, consulta e download do documento
Public Function emitirNFeSincrono(conteudo As String, tpConteudo As String, CNPJ As String, tpDown As String, tpAmb As String, caminho As String, exibeNaTela As Boolean) As String

 'Sistema envia a nota por esta função
 
    Dim Retorno As String
    Dim resposta As String
    Dim statusEnvio As String
    Dim statusConsulta As String
    Dim statusDownload As String
    Dim Motivo As String
    Dim erros As String
    Dim nsNRec As String
    Dim chNFe As String
    Dim cStat As String
    Dim nProt As String

    'Inicia as variáveis vazias
    statusEnvio = ""
    statusConsulta = ""
    statusDownload = ""
    Motivo = ""
    erros = ""
    nsNRec = ""
    chNFe = ""
    cStat = ""
    nProt = ""

    'Envia a NF-e para processamento
    resposta = emitirNFe(conteudo, tpConteudo)

    'Lê o status de retorno
    
    statusEnvio = LerDadosJSON(resposta, "status", "", "")

    'Testa se o envio foi feito com sucesso
    'Se for -6, precisa ler o campo nsNRec, pois quer dizer que o documento está pendente de consulta
    If (statusEnvio = "200") Or (statusEnvio = "-6") Then
        'Se sim, lê o nsNRec
        nsNRec = LerDadosJSON(resposta, "nsNRec", "", "")

        'Aguarda 500 milisegundos antes de consultar o status de processamento
        Sleep (2000)

        'Consulta o status de processamento
        resposta = consultarStatusProcessamento(CNPJ, nsNRec, tpAmb)

        'Lê o status de retorno
        statusConsulta = LerDadosJSON(resposta, "status", "", "")

        'Testa se a consulta foi feita com sucesso (200)
        If (statusConsulta = "200") Then
            'Se sim, lê o cStat da nota
            cStat = LerDadosJSON(resposta, "cStat", "", "")

            'Testa se o cStat é igual a 100 ou 150, pois ambos significam "Autorizado"
            If (cStat = "100") Or (cStat = "150") Then
                'Lê a chave
                chNFe = LerDadosJSON(resposta, "chNFe", "", "")
                FaturamentoNfe.LblChave.Caption = chNFe

                'Lê o protocolo
                nProt = LerDadosJSON(resposta, "nProt", "", "")
                FaturamentoNfe.LblProtocolo.Caption = nProt

                'Lê o motivo
                Motivo = LerDadosJSON(resposta, "xMotivo", "", "")
                FaturamentoNfe.LblStatus.Caption = Motivo

                'Faz o download do documento
                resposta = downloadNFeAndSave(chNFe, tpAmb, tpDown, caminho, exibeNaTela)
                
                'Lê o status de retorno
                statusDownload = LerDadosJSON(resposta, "status", "", "")

                If (statusDownload <> "200") Then
                    Motivo = LerDadosJSON(resposta, "motivo", "", "")
                End If
                
            Else
                'Se o cStat for diferente de 100, lê o motivo da rejeição
                Motivo = LerDadosJSON(resposta, "xMotivo", "", "")
            End If
        Else
            'Se a consulta for diferente de 200, lê o motivo
            Motivo = LerDadosJSON(resposta, "motivo", "", "")
        End If
    'Se o status for -7, quer dizer que o documento já foi processado anteriormente e autorizado, então, podemos ler o nsNRec
    ElseIf (status = "-7") Then
        'Lê o motivo
        Motivo = LerDadosJSON(resposta, "motivo", "", "")
            
        'Lê o nsNRec
        nsNRec = LerDadosJSON(resposta, "nsNRec", "", "")
   
    'Se for -4 ou -2, precisa ler o campo "erros" também, pois ambos significam erro de validação contra o schema
    ElseIf (statusEnvio = "-4") Or (statusEnvio = "-2") Then
        'Lê o motivo
        Motivo = LerDadosJSON(resposta, "motivo", "", "")

        'Lê os erros
        erros = LerDadosJSON(resposta, "erros", "", "")

    'Se for -999 é erro interno, precisa ler o campo erro
    ElseIf (statusEnvio = "-999") Or (statusEnvio = "-5") Then
        'Lê o objeto erro
        erros = Split(resposta, """erro"":""")

        'Lê o motivo do erro
        erros = LerDadosJSON(resposta, "erro", "", "")
        
        erros = LerDadosJSON(erros, "xMotivo", "", "")
    Else
        'Qualquer outro retorno, lê o motivo
        Motivo = LerDadosJSON(resposta, "motivo", "", "")
    End If
    
    'Monta o JSON de retorno
    Retorno = "{"
    Retorno = Retorno & """statusEnvio"":""" & statusEnvio & ""","
    Retorno = Retorno & """statusConsulta"":""" & statusConsulta & ""","
    Retorno = Retorno & """statusDownload"":""" & statusDownload & ""","
    Retorno = Retorno & """cStat"":""" & cStat & ""","
    Retorno = Retorno & """chNFe"":""" & chNFe & ""","
    Retorno = Retorno & """nProt"":""" & nProt & ""","
    Retorno = Retorno & """motivo"":""" & Motivo & ""","
    Retorno = Retorno & """nsNRec"":""" & nsNRec & ""","
    Retorno = Retorno & """erros"":""" & erros & """"
    Retorno = Retorno & "}"
    
    'Grava dados de retorno
    gravaLinhaLog ("[JSON_RETORNO]")
    gravaLinhaLog (Retorno)
    gravaLinhaLog ("")

    emitirNFeSincrono = Retorno
End Function

'Esta função realiza o envio de uma NF-e
Public Function emitirNFe(conteudo As String, tpConteudo As String) As String
    S_Message "Gerando Nota Fiscal - Function emitirNFe..."
    
    Dim url As String
    Dim resposta As String

    'Informa a url para onde deve ser enviado
    url = "https://nfe.ns.eti.br/nfe/issue"

    'Grava dados envio
    gravaLinhaLog ("[ENVIO_DADOS]")
    gravaLinhaLog (conteudo)
        
    'Envia o conteudo para a URL
    resposta = enviaConteudoParaAPI(conteudo, url, tpConteudo)
    
    'Grava resposta API
    gravaLinhaLog ("[ENVIO_RESPOSTA]")
    gravaLinhaLog (resposta)

    emitirNFe = resposta
End Function

'Esta função realiza a consulta o status de processamento de uma NF-e
Public Function consultarStatusProcessamento(CNPJ As String, nsNRec As String, tpAmb As String) As String
    Dim json As String
    Dim url As String
    Dim resposta As String

    'Monta o JSON
    json = "{"
    json = json & """CNPJ"":""" & CNPJ & ""","
    json = json & """nsNRec"":""" & nsNRec & ""","
    json = json & """tpAmb"":""" & tpAmb & """"
    json = json & "}"

    'Informa a url para onde deve ser enviado
    url = "https://nfe.ns.eti.br/nfe/issue/status"
    
    'Grava dados envio
    gravaLinhaLog ("[CONSULTA_DADOS]")
    gravaLinhaLog (json)
        
    'Envia o json para a URL
    resposta = enviaConteudoParaAPI(json, url, "json")
    
    'Grava resposta API
    gravaLinhaLog ("[CONSULTA_RESPOSTA]")
    gravaLinhaLog (resposta)

    consultarStatusProcessamento = resposta
End Function

'Esta função realiza o download de documentos de uma NF-e
Public Function downloadNFe(chNFe As String, tpDown As String, tpAmb As String) As String
    S_Message "Gerando Nota Fiscal - downloadNFe..."
    Dim json As String
    Dim url As String
    Dim resposta As String
        Dim status As String

    'Monta o JSON
    json = "{"
    json = json & """chNFe"":""" & chNFe & ""","
    json = json & """tpDown"":""" & tpDown & ""","
    json = json & """tpAmb"":""" & tpAmb & """"
    json = json & "}"

    'Informa a url para onde deve ser enviado
    url = "https://nfe.ns.eti.br/nfe/get"

    'Grava dados envio
    gravaLinhaLog ("[DOWNLOAD_NFE_DADOS]")
    gravaLinhaLog (json)
        
    'Envia o json para a URL
    resposta = enviaConteudoParaAPI(json, url, "json")
    
    'Lê o status de retorno
    status = LerDadosJSON(resposta, "status", "", "")
        
    'A resposta do download só será gravada em caso de erro, para evitar de gerar um log muito grande
    If (status <> "200") Then
        'Grava resposta API
        gravaLinhaLog ("[DOWNLOAD_NFE_RESPOSTA]")
        gravaLinhaLog (resposta)
    'Se der sucesso, grava apenas o status
    Else
        'Grava status API
        gravaLinhaLog ("[DOWNLOAD_NFE_STATUS]")
        gravaLinhaLog (status)
    End If

    downloadNFe = resposta
End Function

'Esta função realiza o download de documentos de uma NF-e e salva-os
Public Function downloadNFeAndSave(chNFe As String, tpAmb As String, tpDown As String, caminho As String, exibeNaTela As Boolean) As String

    Dim baixarXML As Boolean
    Dim baixarPDF As Boolean
    Dim baixarJSON As Boolean
    Dim xml As String
    Dim json As String
    Dim pdf As String
    Dim status As String
    Dim resposta As String
    
    'Checa se existe o caminho passado para salvar os arquivos
    If Dir(caminho, vbDirectory) = "" Then
        MkDir (caminho)
    End If

    'Checa o que baixar com base no tpDown informado
    If InStr(1, tpDown, "X") Then
        baixarXML = True
    End If
    If InStr(1, tpDown, "P") Then
        baixarPDF = True
    End If
    If InStr(1, tpDown, "J") Then
        baixarJSON = True
    End If

    'Requisição de download do documento
    resposta = downloadNFe(chNFe, tpDown, tpAmb)
    
    'Pega o status de retorno da requisição
    status = LerDadosJSON(resposta, "status", "", "")

    'Se o retorno da API for positivo, salva o que foi solicitado
    If status = "200" Then
        'Checa se deve baixar XML
        If baixarXML = True Then
            xml = LerDadosJSON(resposta, "xml", "", "")
            Call salvarXML(xml, caminho, chNFe, "")
        End If
        'Checa se deve baixar JSON
        If baixarJSON = True Then
            Dim conteudoJSON() As String
            'Separa o JSON da NFe
            conteudoJSON = Split(resposta, """nfeProc"":{")
            json = "{""nfeProc"":{" & conteudoJSON(1)
            Call salvarJSON(json, caminho, chNFe, "")
        End If
        'Checa se deve baixar PDF
        If baixarPDF = True Then
            pdf = LerDadosJSON(resposta, "pdf", "", "")
            Call salvarPDF(pdf, caminho, chNFe, "")
            
            If exibeNaTela Then
                'Abrindo o PDF gerado acima
                ShellExecute 0, "open", caminho & chNFe & "-procNFe.pdf", "", "", vbNormalFocus
            End If
        End If
    Else
        MsgBox ("Ocorreu um erro, veja o Retorno da API para mais informações")
    End If

    downloadNFeAndSave = resposta
End Function

'Esta função realiza o download de eventos de uma NF-e
Public Function downloadEventoNFe(chNFe As String, tpAmb As String, tpDown As String, tpEvento As String, nSeqEvento As String) As String
    Dim json As String
    Dim url As String
    Dim resposta As String

    'Monta o JSON
    json = "{"
    json = json & """chNFe"":""" & chNFe & ""","
    json = json & """tpAmb"":""" & tpAmb & ""","
    json = json & """tpDown"":""" & tpDown & ""","
    json = json & """tpEvento"":""" & tpEvento & ""","
    json = json & """nSeqEvento"":""" & nSeqEvento & """"
    json = json & "}"

    'Informa a url para onde deve ser enviado
    url = "https://nfe.ns.eti.br/nfe/get/event"
    
    'Grava dados envio
    gravaLinhaLog ("[DOWNLOAD_EVENTO_DADOS]")
    gravaLinhaLog (json)
        
    'Envia o json para a URL
    resposta = enviaConteudoParaAPI(json, url, "json")

    'Lê o status de retorno
    status = LerDadosJSON(resposta, "status", "", "")
    
    'A resposta do download só será gravada em caso de erro, para evitar de gerar um log muito grande
    If (status <> "200") Then
        'Grava resposta API
        gravaLinhaLog ("[DOWNLOAD_EVENTO_RESPOSTA]")
        gravaLinhaLog (resposta)
    'Se der sucesso, grava apenas o status
    Else
        'Grava status API
        gravaLinhaLog ("[DOWNLOAD_EVENTO_STATUS]")
        gravaLinhaLog (status)
    End If

    downloadEventoNFe = resposta
End Function

'Esta função realiza o download de eventos de uma NF-e e salva-os
Public Function downloadEventoNFeAndSave(chNFe As String, tpAmb As String, tpDown As String, tpEvento As String, nSeqEvento As String, caminho As String, exibeNaTela As Boolean) As String
    Dim baixarXML As Boolean
    Dim baixarPDF As Boolean
    Dim baixarJSON As Boolean
    Dim xml As String
    Dim json As String
    Dim pdf As String
    Dim status As String
    Dim resposta As String
    
    'Checa se existe o caminho passado para salvar os arquivos
    If Dir(caminho, vbDirectory) = "" Then
        MkDir (caminho)
    End If

    'Checa o que baixar com base no tpDown informado
    If InStr(1, tpDown, "X") Then
        baixarXML = True
    End If
    If InStr(1, tpDown, "P") Then
        baixarPDF = True
    End If
    If InStr(1, tpDown, "J") Then
        baixarJSON = True
    End If

    'Requisição de download do documento
    resposta = downloadEventoNFe(chNFe, tpAmb, tpDown, tpEvento, nSeqEvento)
    
    'Pega o status de retorno da requisição
    status = LerDadosJSON(resposta, "status", "", "")

    'Se o retorno da API for positivo, salva o que foi solicitado
    If status = "200" Then
        'Checa se deve baixar XML
        If baixarXML = True Then
            xml = LerDadosJSON(resposta, "xml", "", "")
            Call salvarXML(xml, caminho, chNFe, nSeqEvento)
        End If
        'Checa se deve baixar JSON
        If baixarJSON = True Then
            json = LerDadosJSON(resposta, "json", "", "")
            Call salvarJSON(json, caminho, chNFe, nSeqEvento)
        End If
        'Checa se deve baixar PDF
        If baixarPDF = True Then
            pdf = LerDadosJSON(resposta, "pdf", "", "")
            Call salvarPDF(pdf, caminho, chNFe, nSeqEvento)
            
            If exibeNaTela Then
                'Abrindo o PDF gerado acima
                ShellExecute 0, "open", caminho & chNFe & nSeqEvento & "-procEvenNFe.pdf", "", "", vbNormalFocus
            End If
        End If
    Else
        MsgBox ("Ocorreu um erro, veja o Retorno da API para mais informações")
    End If

    downloadEventoNFeAndSave = resposta
End Function

'Esta função realiza o cancelamento de uma NF-e
Public Function cancelarNFe(chNFe As String, tpAmb As String, dhEvento As String, nProt As String, xJust As String, tpDown As String, caminho As String, exibeNaTela As Boolean) As String
    Dim json As String
    Dim url As String
    Dim resposta As String
    Dim status As String
    Dim respostaDownload As String
    
    'Monta o JSON
    json = "{"
    json = json & """chNFe"":""" & chNFe & ""","
    json = json & """tpAmb"":""" & tpAmb & ""","
    json = json & """dhEvento"":""" & dhEvento & ""","
    json = json & """nProt"":""" & nProt & ""","
    json = json & """xJust"":""" & xJust & """"
    json = json & "}"
    
    'Informa a URL
    url = "https://nfe.ns.eti.br/nfe/cancel"
    
    'Grava dados envio
    gravaLinhaLog ("[CANCELAMENTO_DADOS]")
    gravaLinhaLog (json)
    
        'Envia o json para a URL
    resposta = enviaConteudoParaAPI(json, url, "json")
        
    'Grava resposta API
    gravaLinhaLog ("[CANCELAMENTO_RESPOSTA]")
    gravaLinhaLog (resposta)
    
    'Lê o status
    status = LerDadosJSON(resposta, "status", "", "")
    StatuscancelarNFe = status
    ProtocoloCancelada = LerDadosJSON(resposta, "nProt", "", "")
    
    
    
    If (status = "200") Then
        respostaDownload = downloadEventoNFeAndSave(chNFe, tpAmb, tpDown, "CANC", "1", caminho, exibeNaTela)
        
        status = LerDadosJSON(respostaDownload, "status", "", "")
        
        'Se der problema no download
        If (status <> "200") Then
            'Retorna a resposta do download
            resposta = respostaDownload
        End If
    Else
        RespostaCancelada = LerDadosJSON(resposta, "motivo", "", "") '& "  " & LerDadosJSON(resposta, "xmotivo", "", "")
    End If
    
    cancelarNFe = resposta
    
End Function

'Esta função realiza a CC-e de uma NF-e
Public Function corrigirNFe(chNFe As String, tpAmb As String, dhEvento As String, nSeqEvento As String, xCorrecao As String, tpDown As String, caminho As String, exibeNaTela As Boolean) As String
    Dim json As String
    Dim url As String
    Dim resposta As String
    Dim status As String
    Dim respostaDownload As String
    
    'Monta o JSON
    json = "{"
    json = json & """chNFe"":""" & chNFe & ""","
    json = json & """tpAmb"":""" & tpAmb & ""","
    json = json & """dhEvento"":""" & dhEvento & ""","
    json = json & """nSeqEvento"":""" & nSeqEvento & ""","
    json = json & """xCorrecao"":""" & xCorrecao & """"
    json = json & "}"
    
    'Informa a URL
    url = "https://nfe.ns.eti.br/nfe/cce"
    
    'Grava dados envio
    gravaLinhaLog ("[CCE_DADOS]")
    gravaLinhaLog (json)
        
    'Envia o json para a URL
    resposta = enviaConteudoParaAPI(json, url, "json")
    
    'Grava resposta API
    gravaLinhaLog ("[CCE_RESPOSTA]")
    gravaLinhaLog (resposta)
    
    'Lê o status
    status = LerDadosJSON(resposta, "status", "", "")
    
    If (status = "200") Then
        respostaDownload = downloadEventoNFeAndSave(chNFe, tpAmb, tpDown, "CCE", nSeqEvento, caminho, exibeNaTela)
        
        status = LerDadosJSON(respostaDownload, "status", "", "")
        
        'Se der problema no download
        If (status <> "200") Then
            'Retorna a resposta do download
            resposta = respostaDownload
        End If
    End If
    
    corrigirNFe = resposta
End Function

'Esta função realiza a consulta de cadastro de contribuinte
Public Function consultarCadastroContribuinte(CNPJCont As String, UF As String, documentoConsulta As String, tpConsulta As String) As String
    Dim json As String
    Dim json2 As String
    Dim url As String
    Dim resposta As String

    'Monta o JSON
    json = "{"
    json = json & """CNPJCont"":""" & CNPJCont & ""","
    json = json & """UF"":""" & UF & ""","
    json = json & """" & tpConsulta & """:""" & documentoConsulta & """"
    json = json & "}"

    'Informa a url para onde deve ser enviado
    url = "https://nfe.ns.eti.br/util/conscad"
    
    'Grava dados envio
    gravaLinhaLog ("[CONSULTA_CADASTRO_DADOS]")
    gravaLinhaLog (json)
        
    'Envia o json para a URL
    resposta = enviaConteudoParaAPI(json, url, "json")
    
    'Grava resposta API
    gravaLinhaLog ("[CONSULTA_CADASTRO_RESPOSTA]")
    gravaLinhaLog (resposta)
    
    'Monta o JSON com a Resposta
    json2 = json2 & """" & resposta & """"
    
    consultarCadastroContribuinte = json2  'resposta
End Function

'Esta função realiza a consulta de situação de uma NF-e
Public Function consultarSituacao(licencaCnpj As String, chNFe As String, tpAmb As String, versao As String) As String
    Dim json As String
    Dim url As String
    Dim resposta As String

    'Monta o JSON
    json = "{"
    json = json & """licencaCnpj"":""" & licencaCnpj & ""","
    json = json & """chNFe"":""" & chNFe & ""","
    json = json & """tpAmb"":""" & tpAmb & ""","
    json = json & """versao"":""" & versao & """"
    json = json & "}"

    'Informa a url para onde deve ser enviado
    url = "https://nfe.ns.eti.br/nfe/stats"
    
    'Grava dados envio
    gravaLinhaLog ("[CONSULTA_SITUACAO_DADOS]")
    gravaLinhaLog (json)
        
    'Envia o json para a URL
    resposta = enviaConteudoParaAPI(json, url, "json")
    
    'Grava resposta API
    gravaLinhaLog ("[CONSULTA_SITUACAO_RESPOSTA]")
    gravaLinhaLog (resposta)
    
    consultarSituacao = resposta
End Function

'Esta função realiza o envio de e-mail de uma NF-e
Public Function enviarEmail(chNFe As String, enviaEmailDoc As String, email) As String
    Dim json As String
    Dim url As String
    Dim resposta As String

    'Monta o JSON
    json = "{"
    json = json & """chNFe"":""" & chNFe & ""","
    json = json & """enviaEmailDoc"":" & enviaEmailDoc & ","
    json = json & """email"":["
    
    'Tratamento para caso tenha sido passado mais de um e-mail no parâmetro "email"
    Dim emails() As String
    Dim I, quantidade As Integer
    
    'Divide por ocorrência de vírgula
    emails = Split(email, ",")
    
    quantidade = UBound(emails)
    
    For I = 0 To quantidade
        If (I = quantidade) Then
            json = json & """" & emails(I) & """"
        Else
            json = json & """" & emails(I) & ""","
        End If
    Next
    
    json = json & "]"
    json = json & "}"

    'Informa a url para onde deve ser enviado
    url = "https://nfe.ns.eti.br/util/resendemail"
    
    'Grava dados envio
    gravaLinhaLog ("[ENVIO_EMAIL_DADOS]")
    gravaLinhaLog (json)
        
    'Envia o json para a URL
    resposta = enviaConteudoParaAPI(json, url, "json")
    
    'Grava resposta API
    gravaLinhaLog ("[ENVIO_EMAIL_RESPOSTA]")
    gravaLinhaLog (resposta)
    
    enviarEmail = resposta
End Function

'Esta função realiza a inutilização de um intervalo de numeração de NF-e
Public Function inutilizar(cUF As String, tpAmb As String, ano As String, CNPJ As String, serie As String, nNFIni As String, nNFFin As String, xJust As String) As String
    Dim json As String
    Dim url As String
    Dim resposta As String

    'Monta o JSON
    json = "{"
    json = json & """cUF"":""" & cUF & ""","
    json = json & """tpAmb"":""" & tpAmb & ""","
    json = json & """ano"":""" & ano & ""","
    json = json & """CNPJ"":""" & CNPJ & ""","
    json = json & """serie"":""" & serie & ""","
    json = json & """nNFIni"":""" & nNFIni & ""","
    json = json & """nNFFin"":""" & nNFFin & ""","
    json = json & """xJust"":""" & xJust & """"
    json = json & "}"

    'Informa a url para onde deve ser enviado
    url = "https://nfe.ns.eti.br/nfe/inut"
    
    'Grava dados envio
    gravaLinhaLog ("[INUTILIZACAO_DADOS]")
    gravaLinhaLog (json)
        
    'Envia o json para a URL
    resposta = enviaConteudoParaAPI(json, url, "json")
    
    'Grava resposta API
    gravaLinhaLog ("[INUTILIZACAO_RESPOSTA]")
    gravaLinhaLog (resposta)
    
    inutilizar = resposta
End Function

'Esta função faz a listagem de nsNRec vinculados a uma chave de NF-e
Public Function listarNSNRecs(chNFe As String) As String
    Dim json As String
    Dim url As String
    Dim resposta As String

    'Monta o JSON
    json = "{"
    json = json & """chNFe"":""" & chNFe & """"
    json = json & "}"

    'Informa a url para onde deve ser enviado
    url = "https://nfe.ns.eti.br/util/list/nsnrecs"
    
    'Grava dados envio
    gravaLinhaLog ("[LISTA_NSNRECS_DADOS]")
    gravaLinhaLog (json)
        
    'Envia o json para a URL
    resposta = enviaConteudoParaAPI(json, url, "json")
    
    'Grava resposta API
    gravaLinhaLog ("[LISTA_NSNRECS_RESPOSTA]")
    gravaLinhaLog (resposta)

    listarNSNRecs = resposta
End Function

'Esta função salva um XML
Public Sub salvarXML(xml As String, caminho As String, chNFe As String, nSeqEvento As String)
    Dim fsT As Object
    Set fsT = CreateObject("ADODB.Stream")
    Dim conteudoSalvar  As String
    Dim localParaSalvar As String

    'Seta o caminho para o arquivo XML
    If (nSeqEvento = "") Then
        localParaSalvar = caminho & chNFe & nSeqEvento & "-procNFe.xml"
    Else
        localParaSalvar = caminho & chNFe & nSeqEvento & "-procEvenNFe.xml"
    End If

    'Remove as contrabarras
    conteudoSalvar = Replace(xml, "\""", "")

    fsT.Type = 2
    fsT.Charset = "utf-8"
    fsT.Open
    fsT.WriteText conteudoSalvar
    fsT.SaveToFile localParaSalvar
End Sub

'Esta função salva um JSON
Public Sub salvarJSON(json As String, caminho As String, chNFe As String, nSeqEvento As String)
    Dim fsT As Object
    Set fsT = CreateObject("ADODB.Stream")
    Dim conteudoSalvar  As String
    Dim localParaSalvar As String

   'Seta o caminho para o arquivo JSON
    If (nSeqEvento = "") Then
        localParaSalvar = caminho & chNFe & nSeqEvento & "-procNFe.json"
    Else
        localParaSalvar = caminho & chNFe & nSeqEvento & "-procEvenNFe.json"
    End If

    conteudoSalvar = json

    fsT.Type = 2
    fsT.Charset = "utf-8"
    fsT.Open
    fsT.WriteText conteudoSalvar
    fsT.SaveToFile localParaSalvar
    
End Sub

'Esta função salva um PDF
Public Function salvarPDF(pdf As String, caminho As String, chNFe As String, nSeqEvento As String) As Boolean
On Error GoTo SAI
    Dim conteudoSalvar  As String
    Dim localParaSalvar As String

    'Seta o caminho para o arquivo PDF
    If (nSeqEvento = "") Then
        localParaSalvar = caminho & chNFe & nSeqEvento & "-procNFe.pdf"
    Else
        localParaSalvar = caminho & chNFe & nSeqEvento & "-procEvenNFe.pdf"
    End If

    Dim fnum
    fnum = FreeFile
    Open localParaSalvar For Binary As #fnum
    Put #fnum, 1, Base64Decode(pdf)
    Close fnum
    Exit Function
SAI:
    MsgBox (Err.Number & " - " & Err.Description), vbCritical
End Function

'Esta função lê os dados de um JSON
Public Function LerDadosJSON(sJsonString As String, key1 As String, key2 As String, key3 As String, Optional key4 As String, Optional key5 As String) As String
      S_Message "Gerando Nota Fiscal - Function LerDadosJSON..."

On Error GoTo err_handler
    Dim oScriptEngine As ScriptControl
    Set oScriptEngine = New ScriptControl
    oScriptEngine.Language = "JScript"
    Dim objJSON As Object
    Set objJSON = oScriptEngine.Eval("(" + sJsonString + ")")
    If key1 <> "" And key2 <> "" And key3 <> "" And key4 <> "" And key5 <> "" Then
        LerDadosJSON = VBA.CallByName(VBA.CallByName(VBA.CallByName(VBA.CallByName(VBA.CallByName(objJSON, key1, VbGet), key2, VbGet), key3, VbGet), key4, VbGet), key5, VbGet)
    ElseIf key1 <> "" And key2 <> "" And key3 <> "" And key4 <> "" Then
        LerDadosJSON = VBA.CallByName(VBA.CallByName(VBA.CallByName(VBA.CallByName(objJSON, key1, VbGet), key2, VbGet), key3, VbGet), key4, VbGet)
    ElseIf key1 <> "" And key2 <> "" And key3 <> "" Then
        LerDadosJSON = VBA.CallByName(VBA.CallByName(VBA.CallByName(objJSON, key1, VbGet), key2, VbGet), key3, VbGet)
    ElseIf key1 <> "" And key2 <> "" Then
        LerDadosJSON = VBA.CallByName(VBA.CallByName(objJSON, key1, VbGet), key2, VbGet)
    ElseIf key1 <> "" Then
        LerDadosJSON = VBA.CallByName(objJSON, key1, VbGet)
        
    End If
Err_Exit:
    Exit Function
err_handler:
    LerDadosJSON = "Error: " & Err.Description
    Resume Err_Exit
End Function

'Esta função lê os dados de um XML
Public Function LerDadosXML(sXml As String, key1 As String, key2 As String) As String
    On Error Resume Next
    LerDadosXML = ""
    
    Set xml = New DOMDocument60
    xml.async = False
    
    If xml.loadXML(sXml) Then
        'Tentar pegar o strCampoXML
        Set objNodeList = xml.getElementsByTagName(key1 & "//" & key2)
        Set objNode = objNodeList.nextNode
        
        Dim Valor As String
        Valor = objNode.Text
        
        If Len(Trim(Valor)) > 0 Then 'CONSEGUI LER O XML NODE
            LerDadosXML = Valor
        End If
        Else
        MsgBox "Não foi possível ler o conteúdo do XML da NFe especificado para leitura.", vbCritical, "ERRO"
    End If
End Function

'Esta função grava uma linha de texto em um arquivo de log
Public Sub gravaLinhaLog(conteudoSalvar As String)
    Dim fsT As Object
    Set fsT = CreateObject("ADODB.Stream")
    Dim localParaSalvar As String
    Dim data As String
    
    'Diretório para salvar os logs
    localParaSalvar = App.Path & "\log\"
    
    'Checa se existe o caminho passado para salvar os arquivos
    If Dir(localParaSalvar, vbDirectory) = "" Then
        MkDir (localParaSalvar)
    End If
    
    'Pega data atual
    data = Format(Date, "yyyyMMdd")
    
    'Diretório + nome do arquivo para salvar os logs
    localParaSalvar = App.Path & "\log\" & data & ".txt"
    
    'Pega data e hora atual
    data = DateTime.Now
    
    Dim fnum
    fnum = FreeFile
    Open localParaSalvar For Append Shared As #fnum
    Print #fnum, data & " - " & conteudoSalvar
    Close fnum
End Sub
