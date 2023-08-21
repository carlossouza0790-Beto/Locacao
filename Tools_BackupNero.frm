VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Begin VB.Form ToolsBackupNero 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Backup direto para o CD"
   ClientHeight    =   5700
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6525
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5700
   ScaleWidth      =   6525
   Begin MSComDlg.CommonDialog ImageFileDialog 
      Left            =   1680
      Top             =   1200
      _ExtentX        =   688
      _ExtentY        =   688
      _Version        =   393216
      DefaultExt      =   "nrg"
      DialogTitle     =   "Select Image File "
      Filter          =   "All Files (*.*)|*.*|Nero Image Files (*.nrg)|*.nrg"
   End
   Begin VB.Frame FrameBackupNero 
      Caption         =   "Dispositivos "
      Height          =   735
      Index           =   0
      Left            =   0
      TabIndex        =   7
      Top             =   600
      Width           =   6495
      Begin VB.ComboBox AvailableDevices 
         Height          =   315
         ItemData        =   "Tools_BackupNero.frx":0000
         Left            =   240
         List            =   "Tools_BackupNero.frx":0002
         TabIndex        =   8
         Top             =   240
         Width           =   5895
      End
   End
   Begin VB.Frame FrameBackupNero 
      Caption         =   "Progresso"
      Height          =   735
      Index           =   1
      Left            =   0
      TabIndex        =   3
      Top             =   1440
      Width           =   6495
      Begin ComctlLib.ProgressBar ProgressBarBackupNero 
         Height          =   375
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   5895
         _ExtentX        =   10398
         _ExtentY        =   661
         _Version        =   327682
         Appearance      =   1
      End
   End
   Begin VB.TextBox txtMessages 
      Height          =   2175
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   3360
      Width           =   6255
   End
   Begin VB.Frame FrameBackupNero 
      Caption         =   "Mensagens"
      Height          =   2535
      Index           =   3
      Left            =   0
      TabIndex        =   1
      Top             =   3120
      Width           =   6495
   End
   Begin VB.Frame FrameBackupNero 
      Caption         =   "Controle de Gravação"
      Height          =   735
      Index           =   2
      Left            =   0
      TabIndex        =   2
      Top             =   2280
      Width           =   6495
      Begin VB.CommandButton Burn 
         Caption         =   "Iniciar Backup direto no CD"
         Height          =   375
         Left            =   240
         TabIndex        =   6
         Top             =   240
         Width           =   4215
      End
      Begin VB.CommandButton btnAbort 
         Caption         =   "Abortar"
         Height          =   375
         Left            =   4680
         TabIndex        =   5
         Top             =   240
         Width           =   1455
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   2400
      Top             =   4200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DefaultExt      =   "mp3"
      Filter          =   "All Files (*.*)|*.*|MP3 Files (*.mp3)|*.mp3"
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   0
      Top             =   240
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_BackupNero.frx":0004
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_BackupNero.frx":0E58
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toobotoes 
      Align           =   1  'Align Top
      Height          =   600
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   6525
      _ExtentX        =   11509
      _ExtentY        =   1058
      ButtonWidth     =   1032
      ButtonHeight    =   1005
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   1
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "KeySair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   2
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "ToolsBackupNero"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'Dim FSO As New FileSystemObject
'Dim DatabaseBackup As String
'
'Public WithEvents Nero As Nero
'Public Drives As INeroDrives
'Public WithEvents Drive As NeroDrive
'Public cnt As Integer
'Public Folder As INeroFolder
'Public strMessages As String
'
'Private Function NameFromPath(strPath As String) As String
'            Dim lngPos          As Long
'            Dim strPart         As String
'            Dim blnIncludesFile As Boolean
'
'            lngPos = InStrRev(strPath, "\")
'            blnIncludesFile = InStrRev(strPath, ".") > lngPos
'            strPart = ""
'
'            If lngPos > 0 Then
'                If blnIncludesFile Then
'                    strPart = Right$(strPath, Len(strPath) - lngPos)
'                End If
'            End If
'
'            NameFromPath = strPart
'End Function
'
'Private Sub btnAbort_Click()
'         Nero.Abort
'End Sub
'
'Private Sub Burn_Click()
'            Dim Drives As INeroDrives
'            Dim isotrack As NeroISOTrack
'            Dim file As NeroFile
'
'            'on error GoTo handle_error
'            btnAbort.Enabled = True
'            Burn.Enabled = False
'            txtMessages.Text = vbNullString
'
'            Set Folder = New NeroFolder
'            Set Drives = Nero.GetDrives(NERO_MEDIA_CDR)
'            Set Drive = Drives(AvailableDevices.ListIndex)
'
'            Set isotrack = New NeroISOTrack
'            isotrack.Name = "BKP" & F_Zero(CStr(Day(Date)), 2) & F_Zero(CStr(Month(Date)), 2) & F_Zero(CStr(Year(Date)), 2)
'            isotrack.RootFolder = Folder
'
'            Set file = New NeroFile
'            Folder.Files.Add file
'            file.Name = NameFromPath(DatabaseBackup)
'            file.SourceFilePath = DatabaseBackup
'
'            isotrack.BurnOptions = NERO_BURN_OPTION_CREATE_ISO_FS + NERO_BURN_OPTION_USE_JOLIET
'            Drive.BurnIsoAudioCD "Artista ", "Titulo", 0, isotrack, Nothing, Nothing, NERO_BURN_FLAG_SIMULATE + NERO_BURN_FLAG_WRITE, 4, NERO_MEDIA_CDRW
'            Exit Sub
'
'handle_error:
'            strMessages = strMessages + Err.Description + Chr(13) + Chr(10) + Nero.LastError
'            txtMessages.Text = strMessages
'End Sub
'
'Private Sub drive_OnAborted(Abort As Boolean)
'            Abort = False
'End Sub
'
'Private Sub drive_OnAddLogLine(TextType As NEROLib.NERO_TEXT_TYPE, Text As String)
'            strMessages = strMessages + Text + Chr(13) + Chr(10)
'            txtMessages.Text = strMessages
'End Sub
'
'Private Sub drive_OnDoneBurn(StatusCode As NEROLib.NERO_BURN_ERROR)
'            strMessages = strMessages + Chr(13) + Chr(10) + Nero.ErrorLog + Chr(13) + Chr(10)
'            strMessages = strMessages + Nero.LastError + Chr(13) + Chr(10)
'            strMessages = strMessages + "gravação terminada. "
'
'            If StatusCode <> NEROLib.NERO_BURN_OK Then
'                strMessages = strMessages + "NOT (" & StatusCode & ")"
'            End If
'            strMessages = strMessages + "com sucesso! " + Chr(13) + Chr(10)
'            txtMessages.Text = strMessages
'
'            btnAbort.Enabled = False
'            Burn.Enabled = True
'            ProgressBarBackupNero.Value = 0
'End Sub
'
'Private Sub drive_OnDoneWaitForMedia(Success As Boolean)
'            strMessages = strMessages + "Aguardando midia." + Chr(13) + Chr(10)
'            txtMessages.Text = strMessages
'End Sub
'
'Private Sub drive_OnProgress(ProgressInPercent As Long, Abort As Boolean)
'            Abort = False
'            ProgressBarBackupNero.Value = ProgressInPercent
'End Sub
'
'Private Sub drive_OnSetPhase(Text As String)
'            strMessages = strMessages + Text + Chr(13) + Chr(10)
'            txtMessages.Text = strMessages
'End Sub
'
'Private Sub Form_Initialize()
'            Dim myIndex As Long
'
'            Set Nero = New Nero
'
'            ProgressBarBackupNero.Value = 0
'            strMessages = ""
'            Dim Drives As INeroDrives
'            Set Drives = Nero.GetDrives(NERO_MEDIA_CDR)
'
'            For myIndex = 0 To Drives.Count - 1
'                AvailableDevices.AddItem Drives(myIndex).DeviceName, myIndex
'            Next
'            AvailableDevices.ListIndex = 0
'
'ErrHandler:
'            Exit Sub
'End Sub
'
'Private Sub Form_Load()
'          S_CentralizaWin GestaoEmpresarial, ToolsBackupNero, 800
'          If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'          Show
'
'          ''on error GoTo errSBackupDatabase
'          S_Message "Iniciando a compactação"
'                        'Testando a base aberta
'                        dbDatabase.Close
'                        Set dbDatabase = DBEngine.Workspaces(0).OpenDatabase(IniPathDataBase, True)
'
'                        'fecha a base
'                        dbDatabase.Close
'                        Workspaces(0).Close
'                        Set dbDatabase = Nothing
'
'           S_Message "Auto backup e compactacao"
'                           Let DatabaseBackup = IniPathFileBackup & "\BKP" & F_Zero(CStr(Day(Date)), 2) & F_Zero(CStr(Month(Date)), 2) & F_Zero(CStr(Year(Date)), 2) & ".mdb"
'                           If Not FSO.FolderExists(IniPathFileBackup) Then FSO.CreateFolder (IniPathFileBackup)
'
'                           'copia para pasta
'                           FSO.CopyFile IniPathDataBase, DatabaseBackup
'
'           S_EndOFMessage
'
'errSBackupDatabase:
'                 Select Case Err.Number
'                           Case 3420
'                                   Resume Next
'                           Case 3356
'                                  S_ErroBox "Existem usuário conectado com a Base", _
'                                                "Avise o(s) usuário(s) para sair do sistema", _
'                                                "Recuperação e Compactação Interrompida"
'                                  Exit Sub
'                 End Select
'End Sub
'
'Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'          Set dbDatabase = DBEngine.Workspaces(0).OpenDatabase(IniPathDataBase)
'End Sub
'
'Private Sub nero_OnFileSelImage(FileName As String)
'            ImageFileDialog.CancelError = True
'
'            'on error GoTo ErrHandler
'            ImageFileDialog.Flags = cdlOFNHideReadOnly
'            ImageFileDialog.FilterIndex = 2
'            ImageFileDialog.ShowOpen
'            FileName = ImageFileDialog.FileName
'
'ErrHandler:
'            Exit Sub
'End Sub
'
'Private Sub nero_OnMegaFatal()
'            strMessages = strMessages + "Ocorreu um erro fatal." + Chr(13) + Chr(10)
'            txtMessages.Text = strMessages
'End Sub
'
'Private Sub nero_OnNonEmptyCDRW(Response As NEROLib.NERO_RESPONSE)
'            strMessages = strMessages + "CD-RW não esta vazio!" + Chr(13) + Chr(10)
'            txtMessages.Text = strMessages
'            Response = NERO_RETURN_EXIT
'End Sub
'
'Private Sub nero_OnRestart()
'            strMessages = strMessages + "O sistema esta sendo inicializado." + Chr(13) + Chr(10)
'            txtMessages.Text = strMessages
'End Sub
'
'Private Sub nero_OnWaitCD(WaitCD As NEROLib.NERO_WAITCD_TYPE, WaitCDLocalizedText As String)
'            strMessages = strMessages + WaitCDLocalizedText + Chr(13) + Chr(10)
'            txtMessages.Text = strMessages
'End Sub
'
'Private Sub nero_OnWaitCDDone()
'            strMessages = strMessages + "Esperando por um CD." + Chr(13) + Chr(10)
'            txtMessages.Text = strMessages
'End Sub
'
'Private Sub nero_OnWaitCDMediaInfo(LastDetectedMedia As NEROLib.NERO_MEDIA_TYPE, LastDetectedMediaName As String, RequestedMedia As NEROLib.NERO_MEDIA_TYPE, RequestedMediaName As String)
'            strMessages = strMessages + "Esperando por uma mídia particular: " + Chr(13) + Chr(10)
'            strMessages = strMessages + RequestedMediaName + Chr(13) + Chr(10)
'            txtMessages.Text = strMessages
'End Sub
'
'Private Sub nero_OnWaitCDReminder()
'        strMessages = strMessages + "Aguardando CD no Drive..." + Chr(13) + Chr(10)
'        txtMessages.Text = strMessages
'End Sub
'
'Private Sub Toobotoes_ButtonClick(ByVal Button As MSComctlLib.Button)
'          Select Case Button.Key
'                   Case "KeySair": Unload FerBackupNero
'          End Select
'End Sub
Private Sub Form_Load()

End Sub
