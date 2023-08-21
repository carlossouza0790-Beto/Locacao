Attribute VB_Name = "BasINI"
Option Explicit

Rem *** Variaveis de configuração do sistema pelo arquivo INI
        '-------------- REGISTROS ------------'
        ' Posicionamento
        Public IniRegisterPositioning As Integer
        
        'Environment - Gravação
        Public IniRegisterRecordAny As Boolean
        Public IniRegisterFileLog As Boolean
        
        'Environment - Padronização
        Public IniRegisterLettersUpper As Boolean
        Public IniRegisterRemoveAccentedCharacters As Boolean
        Public IniRegisterResearchCep As Boolean
        
        'Environment - Suporte
        Public IniRegisterSuportEmailErr As Boolean
        Public IniRegisterSuportShortcutKey As Boolean
        
        'Path
        Public IniPathDataBase As String
        Public IniPathStructureReport As String
        Public IniPathSystemOfHelp As String
        Public IniPathCopyArea As String
        Public IniPathImageArea As String
        Public IniPathTextStructure As String
        Public IniPathMainLogo As String
        '-------------------------------------'
        
       'Environment - Flag to show
       Public IniToShowDatesAutomatic As Boolean
       Public IniToShowNotStandard As Boolean
       Public IniToShowListCombo As Boolean
       Public IniToShowComboCode As Boolean
       Public IniToShowComboFirstInformation As Boolean
       Public IniToShowExtenseDate As Boolean
       Public IniToShowNameShotCut As Boolean
       
        
        'Holiday
        Public IniHolidayBefore As Boolean
        Public IniHolidayAfter As Boolean
        Public IniHolidayToAccept As Boolean

        'Validation
        Public IniValidationCnpj As Boolean
        Public IniValidationCpf As Boolean
        Public IniValidationStateRegistration As Boolean

        'Report - Propriedades
        Public IniReportPropertiesCloseButton As Boolean
        Public IniReportPropertiesExportButton As Boolean
        Public IniReportPropertiesGroupTree As Boolean
        Public IniReportPropertiesNavigationControls As Boolean
        Public IniReportPropertiesPrintButton As Boolean
        Public IniReportPropertiesProgressControl As Boolean
        Public IniReportPropertiesRefreshButton As Boolean
        Public IniReportPropertiesSearchControl As Boolean
        Public IniReportPropertiesSearchExpertButton As Boolean
        Public IniReportPropertiesSelectExpertButton As Boolean
        Public IniReportPropertiesStopButton As Boolean
        Public IniReportPropertiesZoomControl As Boolean
        'Report - Efeitos
        Public IniReportEffectDisplayZebrarDetails As Boolean
        Public IniReportEffectDisplayLogotipo As Boolean
        Public IniReportEffectLogotipoPath As String
        Public IniReportEffectDisplayPathEstructure As Boolean
        Public IniReportEffectDisplayWindowsMax As Boolean
        'Report - Parametrizacao
        Public IniReportParameterMarketing As String
        Public IniReportParameterObservation As String
        'Report - Preview
        Public IniReportPreviewToGenerateDirectLabelInTheEnvelope As Boolean
        Public iniReportPreviewToGenerateDirectCheckInThePrintedPaper  As Boolean
        
        'Color
        Public IniColorGoFocus As Variant
        Public IniColorLostFocus As Variant
        Public IniColorCellCurrent As Variant
        Public IniColorFirstZebrado As Variant
        Public IniColorSecontZebrado As Variant

        'Produtc
        Public IniNFLastNumberNF As Long
        
        Rem *** PAINEL DE MANUTENÇÃO INTERNA ***
        Public IniToEnvironmentTratamentoDeErros As Boolean
        Rem ********************************
        
       'Financier
        Public IniFinancierAmount As Integer
        
        'Cheques
        Public IniCheckComplement As String
        Rem ********************************

Rem *** CREATE FILE INI DEFAULT CONFIGURATION ***
Public Sub S_CreateIni()
        On Error GoTo errS_IniDefault
        
        'Environment - Posicionamento
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "Positioning", 2
        
        'Environment - Gravação
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "RecordAny", 0
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "FieldLast", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "FileLog", 0
        
        'Environment - Padronização
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "LettersUpper", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "RemoveAccentedCharacters", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "ResearchCep", 0
        
        'Environment - Suporte
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "EmailErr", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "Historic", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Register", "ShortcutKey", 1
        
        'Path
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "DataBase", App.Path & "\Locação.mdb"
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "StructureReport", App.Path & "\Relatorios\"
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "SystemOfHelp", App.Path & "\Documentos\"
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "CopyArea", App.Path & "\Backup"
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "ImageArea", App.Path & "\Imagens"
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "TextStructure", App.Path & "\Documentos\"
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "MainLogo", App.Path & "\Imagens\Logomarca.jpg"
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "BannerLogo", App.Path & "\Imagens\Logomarca.jpg"
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "CheckRequisition", App.Path & "\Imagens\CheckMaoDeObra.ico"
                
        
        
        
'        ' Information
'        S_WriteINI App.Path & "\Inicializador.ini", "Information", "InformationDatesExecution", Format(Date, cMaskDateTwo)
'        S_WriteINI App.Path & "\Inicializador.ini", "Information", "InformationVersion", CStr(App.Major) & "." & CStr(App.Minor) & "." & CStr(App.Revision)
'
'        'Environment - Flag to show
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowApresentation", 0
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowBarOfShortcut", 1
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowShortcutKeyboardKeys", 1
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowDatesAutomatic", 1
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowButtonEmail", 1
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowNotStandard", 1
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowWindowsWithEffect", 0
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowListCombo", 1
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowComboCode", 1
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowComboFirstInformation", 0
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowGridMain", 1
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowNewCode", 0
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowExtenseDate", 1
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowNameShotCut", 0
'        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowHelpFields", 1
'
'        'Environment - Climatização
'        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionToAskForBackup", 0
'        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionInformSpaceInHD", 0
'        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionFileEspiao", 0
'        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionToShowBar", 0
'        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionStartWindows", 0
'        'Environment - Posicionamento
'        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionRegisterPositioning", 1
'        'Environment - Gravação
'        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionChangeRecordAny", 0
'        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionChangeFieldLast", 1
'        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionChangeFileLog", 0
'        'Environment - Padronização
'        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionLettersUpper", 1
'        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionRemoveAccentedCharacters", 1
'        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionResearchCep", 1
'
'        ' Positioning
'        S_WriteINI App.Path & "\Inicializador.ini", "Positioning", "PositioningFirstRegister", 0
'        S_WriteINI App.Path & "\Inicializador.ini", "Positioning", "PositioningLastRegister", 0
'        S_WriteINI App.Path & "\Inicializador.ini", "Positioning", "PositioningCurrentRegister", 1

        'Holiday
        S_WriteINI App.Path & "\Inicializador.ini", "Holiday", "HolidayBefore", 0
        S_WriteINI App.Path & "\Inicializador.ini", "Holiday", "HolidayAfter", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Holiday", "HolidayToAccept", 0

        'Validation
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationCnpj", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationCpf", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationEmail", 1
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationCard", 0
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationStateRegistration", 0

        'Report - Propriedades
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesCloseButton", 1
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesExportButton", 1
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesGroupTree", 0
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesNavigationControls", 1
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesPrintButton", 1
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesProgressControl", 1
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesRefreshButton", 1
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesSearchControl", 1
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesSearchExpertButton", 0
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesSelectExpertButton", 0
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesStopButton", 1
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesZoomControl", 1
        'Report - Efeitos
        S_WriteINI App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayZebrarDetails", 1
        S_WriteINI App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayLogotipo", 1
        S_WriteINI App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectLogotipoPath", App.Path & "\Imagens\Logomarca.jpg"
        S_WriteINI App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayPathEstructure", 1
        S_WriteINI App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayWindowsMax", 1
        'Report - Parametrizacao
        S_WriteINI App.Path & "\Inicializador.ini", "ReportParameter", "ReportParameterMarketing", "Hibridus Tecnologia"
        S_WriteINI App.Path & "\Inicializador.ini", "ReportParameter", "ReportParameterObservation", "Gestão de Locação e Equipamentos"
        'Report - Preview
        S_WriteINI App.Path & "\Inicializador.ini", "ReportPreview", "ReportPreviewToGenerateDirectLabelInTheEnvelope", 0
        S_WriteINI App.Path & "\Inicializador.ini", "ReportPreview", "ReportPreviewToGenerateDirectCheckInThePrintedPaper", 0
        
        'Color
        S_WriteINI App.Path & "\Inicializador.ini", "Color", "ColorGoFocus", vbYellow
        S_WriteINI App.Path & "\Inicializador.ini", "Color", "ColorLostFocus", vbWhite
        S_WriteINI App.Path & "\Inicializador.ini", "Color", "ColorCellCurrent", vbRed
        S_WriteINI App.Path & "\Inicializador.ini", "Color", "ColorFirstZebrado", vbMagenta
        S_WriteINI App.Path & "\Inicializador.ini", "Color", "ColorSecontZebrado", vbCyan

        'e-Mail
        S_WriteINI App.Path & "\Inicializador.ini", "Email", "ExitEmail", 2
        S_WriteINI App.Path & "\Inicializador.ini", "Email", "DoorEmail", 25
        S_WriteINI App.Path & "\Inicializador.ini", "Email", "ServiceEmail", "zuardina@yahoo.com.br"
        S_WriteINI App.Path & "\Inicializador.ini", "Email", "UserName", "zuardina"
        S_WriteINI App.Path & "\Inicializador.ini", "Email", "PasswordEmail", vbNullString
        
        'Estoque
        S_WriteINI App.Path & "\Inicializador.ini", "Product", "ProductControl", vbNullString
        
        'Notas Fiscais
        S_WriteINI App.Path & "\Inicializador.ini", "NF", "LastNumberNF", "000000"
        
        Rem *** PAINEL DE MANUTENÇÃO INTERNA ***
        S_WriteINI App.Path & "\Inicializador.ini", "EnvironmentiInterno", "ToEnvironmentTratamentoDeErros", 0
        Rem ********************************
        
        Exit Sub
        
errS_IniDefault:
      
End Sub
Rem ****************************************

Rem *** LOAD TO FILE ***
Public Sub S_LoadINI()
        On Error GoTo errS_LoadINI
        
        Rem *** REGISTRO ***
        IniRegisterPositioning = F_ReadINI(App.Path & "\Inicializador.ini", "Register", "Positioning")
        
        'Gravação
        IniRegisterRecordAny = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "RecordAny"), 1, 0)
        IniRegisterFileLog = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "FileLog"), 1, 0)

        'Environment - Padronização
        IniRegisterLettersUpper = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "LettersUpper"), 1, 0)
        IniRegisterRemoveAccentedCharacters = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "RemoveAccentedCharacters"), 1, 0)
        IniRegisterResearchCep = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "ResearchCep"), 1, 0)
        
        'Environment - Suport
        IniRegisterSuportEmailErr = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "EmailErr"), 1, 0)
        IniRegisterSuportShortcutKey = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Register", "ShortcutKey"), 1, 0)
        
        'Path
        IniPathDataBase = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "DataBase")
        IniPathStructureReport = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "StructureReport")
        IniPathSystemOfHelp = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "SystemOfHelp")
        IniPathCopyArea = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "CopyArea")
        IniPathImageArea = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "ImageArea")
        IniPathTextStructure = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "TextStructure")
        IniPathMainLogo = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "MainLogo")
        Rem ****************

        
        'Environment - Flag to show
        IniToShowDatesAutomatic = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowDatesAutomatic"), 1, 0)
        IniToShowNotStandard = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowNotStandard"), 1, 0)
        IniToShowListCombo = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowListCombo"), 1, 0)
        IniToShowComboCode = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowComboCode"), 1, 0)
        IniToShowComboFirstInformation = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowComboFirstInformation"), 1, 0)
        IniToShowExtenseDate = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowExtenseDate"), 1, 0)
        IniToShowNameShotCut = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowNameShotCut"), 1, 0)
                
       
        ' Positioning
        'IniPositioningFirstRegister = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Positioning", "PositioningFirstRegister"), 1, 0)
        'IniPositioningLastRegister = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Positioning", "PositioningLastRegister"), 1, 0)
        'IniPositioningCurrentRegister = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Positioning", "PositioningCurrentRegister"), 1, 0)

        'Holiday
        IniHolidayBefore = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Holiday", "HolidayBefore"), 1, 0)
        IniHolidayAfter = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Holiday", "HolidayAfter"), 1, 0)
        IniHolidayToAccept = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Holiday", "HolidayToAccept"), 1, 0)

        'Validation
        IniValidationCnpj = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Validation", "ValidationCnpj"), 1, 0)
        IniValidationCpf = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Validation", "ValidationCpf"), 1, 0)
        IniValidationStateRegistration = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Validation", "ValidationStateRegistration"), 1, 0)

        'Report - Propriedades
        IniReportPropertiesCloseButton = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesCloseButton"), 1, 0)
        IniReportPropertiesExportButton = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesExportButton"), 1, 0)
        IniReportPropertiesGroupTree = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesGroupTree"), 1, 0)
        IniReportPropertiesNavigationControls = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesNavigationControls"), 1, 0)
        IniReportPropertiesPrintButton = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesPrintButton"), 1, 0)
        IniReportPropertiesProgressControl = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesProgressControl"), 1, 0)
        IniReportPropertiesRefreshButton = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesRefreshButton"), 1, 0)
        IniReportPropertiesSearchControl = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesSearchControl"), 1, 0)
        IniReportPropertiesSearchExpertButton = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesSearchExpertButton"), 1, 0)
        IniReportPropertiesSelectExpertButton = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesSelectExpertButton"), 1, 0)
        IniReportPropertiesStopButton = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesStopButton"), 1, 0)
        IniReportPropertiesZoomControl = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesZoomControl"), 1, 0)
        'Report - Efeitos
        IniReportEffectDisplayZebrarDetails = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayZebrarDetails"), 1, 0)
        IniReportEffectDisplayLogotipo = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayLogotipo"), 1, 0)
        IniReportEffectLogotipoPath = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectLogotipoPath"), 1, 0)
        IniReportEffectDisplayPathEstructure = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayPathEstructure"), 1, 0)
        IniReportEffectDisplayWindowsMax = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayWindowsMax"), 1, 0)
        'Report - Parametrização
        IniReportParameterMarketing = F_ReadINI(App.Path & "\Inicializador.ini", "ReportParameter", "ReportParameterMarketing")
        IniReportParameterObservation = F_ReadINI(App.Path & "\Inicializador.ini", "ReportParameter", "ReportParameterObservation")
        'Report - Preview
        IniReportPreviewToGenerateDirectLabelInTheEnvelope = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportPreview", "ReportPreviewToGenerateDirectLabelInTheEnvelope"), 1, 0)
        iniReportPreviewToGenerateDirectCheckInThePrintedPaper = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportPreview", "ReportPreviewToGenerateDirectCheckInThePrintedPaper"), 1, 0)
        

        'Color
        IniColorGoFocus = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorGoFocus")
        IniColorLostFocus = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorLostFocus")
        IniColorCellCurrent = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorCellCurrent")
        IniColorFirstZebrado = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorFirstZebrado")
        IniColorSecontZebrado = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorSecontZebrado")

        'Notas Fiscais
        IniNFLastNumberNF = F_ReadINI(App.Path & "\Inicializador.ini", "NF", "LastNumberNF")
        
        Rem *** PAINEL DE MANUTENÇÃO INTERNA ***
        IniToEnvironmentTratamentoDeErros = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "EnvironmentInterno", "ToEnvironmentTratamentoDeErros"), 1, 0)
        Rem ********************************
        
        Exit Sub

errS_LoadINI:
       Resume Next
End Sub
Rem *****************
