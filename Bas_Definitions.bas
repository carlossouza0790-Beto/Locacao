Attribute VB_Name = "BasDefinitions"
Option Explicit

Rem *** CONSTANTES DE LICENCA ***
        Public DataDemo As String
        Public Const GUI = "4BE96C57-F3BF-11D6-A57D-B2A419659821"
        Public Const TokenSoftwareHouse = "109e54eae23cf39317322126decf459f"
        Public Const CNPJSoftwareHouse = "08852298000170"
Rem ***

Rem ***

Rem *** CONSTANTES *****************************
        Public Const CB_ERR = (-1)
        Public Const CB_FINDSTRING = &H14C
        Public Const CASE_SENSITIVE_PASSWORD = False
        Public Const nBUFFER As Long = 1024
Rem ********************************************

Rem *** CONSTANTES DE RELATORIO ***
       Public Const cOpcaoDireta = True
       Public Const cOpcaoInDireta = False
Rem ****************************

Rem *** CONSTANCIAS DEO SISTEMA
        Public Const cMaskPhone = "####-####"
        Public Const cMaskCep = "#####-###" '"00000-000"
        Public Const cMaskCurrency = "###,##0.00; ###,##0.00;0;\n\u\l\o"
        Public Const cMaskCurrencyTree = "###,##0.000; ###,##0.000;0;\n\u\l\o"
        Public Const cMaskCurrencyEstoque = "###,##0.0000; -###,##0.0000;0;\n\u\l\o"
        Public Const cMaskCurrencySimple = "###,##0.00"
        Public Const cMaskDateFour = "dd/mm/yyyy"
        Public Const cMaskDateTwo = "dd/mm/yy"
        Public Const cMaskDateSql = "mm/dd/yyyy"
        Public Const cMaskTime = "99:99"
        Public Const cMaskCpf = "@@@.@@@.@@@-@@"
        Public Const cMaskCnpj = "@@.@@@.@@@/@@@@-@@"
        Public Const cMaskNirc = "@@.@@@.@@@.@@@"
        Public Const cMaskDateRemittance = "ddmmyy"
        Public Const cMaskPlate = "???-####"
        Public Const cMaskEmpty = " "
        
        Public Const cMaskPhoneText = "____-____"
        Public Const cMaskCepText = "_____-___"
        Public Const cMaskTimeText = "__:__"
        Public Const cMaskPlateText = "___-____"
        Public Const cMaskProdutoText = "__.__.__"
        
        Public Const HELP_CONTENTS = &H3&
        Public Const cErrResumeNext = 0
        Public Const cErrResume = 1
        Public Const cErrExit = 2
        Public Const cErrEnd = 3
        Public Const cErrStop = 4
Rem ***

Rem *** DEFINE OF COLOR ***
       Public Const cTableCorFundoCabecalho = "#060125"     'azul escuro
       Public Const cTableCorFonteCabecalho = "white"       'branco
       Public Const cTableCorFundoLinhaBranca = "#F7F7F7"   'branco do logo bmw
Rem ********************

Rem *** Variant array **************
       Public pToSearchGenerality(1 To 5) As String
       Public pToReportOption() As String
Rem ****************************

Rem *** CONSTANTES DE NAVEGAÇÃO DE REGISTROS ***
        Public Const MOVE_FIRST = 0
        Public Const MOVE_PREVIOUS = 1
        Public Const MOVE_NEXT = 2
        Public Const MOVE_LAST = 3
Rem ********************************************

Rem *** VARIABLE IN THE SYSTEM ***
        Public Ret As String, RetLen
        Public m_SortColumn As Integer
        Public m_SortOrder As SortSettings
        Public CountForButton As Integer
Rem **************************

Rem *** variaveis de controle *******
        'Public pWhatDate As Date
        Public pExtensiveLineOne As String
        Public pExtensiveLineTwo As String
        Public pControlsImpression As Boolean
        
        Public pContadorLoop As Integer
        Public pLinhaGrade As Integer
        Public pPrevButton As Integer
        'Public pLogico As Boolean
        'Public pEmailCurrent As String
        Public pAtivarRelatorio As String
        Public SqlView As String
        Public VersaoWin As String
        Public NomeCaption As String
        Public pRecordCountActual As Long
        Public rstView As New ADODB.Recordset
        Public Controles As Control
        
Rem *********************************

Rem *** VARIABLE IN THE CORPORATION ***
       Public EmpresaID As Integer
       Public EmpresaNome As String
       Public EmpresaFantasia As String
       Public EmpresaCNPJ As String
       Public IEEmpresa As String
       Public FoneEmpresa As String
       Public CidadeEmpresa As String
       Public CepEmpresa As String
       Public EnderecoEmpresa As String
       Public NumeroEmpresa As String
       Public BairroEmpresa As String
       Public EstadoEmpresa As String
       Public NomeDoCliente As String
       Public EmpresaLogotipo As StdPicture
       Public FinanceiroOperation As Boolean
       Public FinanceiroType As Boolean
       Public IDCliente As Integer
Rem *******************************

Rem *** CONTROLE DE SENHAS E ACESSOS *********
        Public pRegistoOk As Boolean
        Public plOpenBase As Boolean
        Public pFlagPassword As Boolean
        Public UsuarioLogado As String
        Public IDUsuario As Integer
        Public NomeUsuario As String
        Public pPerfilUsuario As String
Rem ***************************************

Rem *** CONTROLE DE CAIXA ***
       Public pFlagParcelamento As Boolean
Rem **********************

Rem *** RETORNO DA VERIFICAÇÃO SE EXISTE A TABELA ***
       Public pResearchTables As String
Rem *************************************************

Rem *** FINANCEIRO
     Public pFinanceiroOperation As Boolean
     Public pFinanceiroType As Boolean
Rem *************************************************

Rem *** Imagem do Form Principal
     Public pImagemCarregada As Boolean

Rem *** Consulta CEP

    Public CEP_Rua As String
    Public CEP_Estado As String
    Public CEP_Cidade As String
    Public CEP_Bairro As String
    Public CEP_Logradouro As String
    Public CEP_Retorno As String

Rem *** Utilizar Modulo Mobile
    Public FlagModuloMObile As Boolean
    Public UrlMobile As String
    Public FlagBaixaReceita As Boolean
    Public FlagEmitirNFe  As Boolean
    Public FlagContratoComSubRelatorio As Boolean
    Public FlagModuloManutencao As Boolean
    Public FlagPrazoLocacaoInclusive As Boolean
    Public FlagControleSerieFaturas As Boolean
    Public FlagDescricaoUnicaFatura As Boolean
    Public SubGrupoPadrao As Integer


Rem *** RETORNO DA NOTA FISCAL
    Public StatuscancelarNFe As String
    Public ProtocoloCancelada As String
    Public RespostaNotaCancela As String
    Public TipoNota As String
       
Rem *** BOLETOS
    Public FBoletoX As spdBoletoX


