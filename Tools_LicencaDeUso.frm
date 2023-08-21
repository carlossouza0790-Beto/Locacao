VERSION 5.00
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form ToolsLicencaDeUso 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Licença de Uso"
   ClientHeight    =   3000
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7035
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3000
   ScaleWidth      =   7035
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Height          =   915
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   6975
      _ExtentX        =   12303
      _ExtentY        =   1614
      ForeColorCaption=   -2147483630
      BorderStyle     =   1
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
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
      ForeColorCaption=   -2147483630
      Picture         =   "Tools_LicencaDeUso.frx":0000
   End
   Begin VB.CommandButton CommandLicenca 
      Caption         =   "A&vançar >>"
      Enabled         =   0   'False
      Height          =   495
      Index           =   0
      Left            =   3720
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2400
      Width           =   1455
   End
   Begin VB.CommandButton CommandLicenca 
      Caption         =   "&Cancelar"
      Height          =   495
      Index           =   1
      Left            =   5385
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2400
      Width           =   1455
   End
   Begin rdActiveDate.ActiveDate actLicencaDeUso 
      Height          =   315
      Left            =   2520
      TabIndex        =   1
      Top             =   1680
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   556
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      FontName        =   "MS Sans Serif"
      FontSize        =   8,25
   End
   Begin MSComctlLib.ImageList imaMenuLocal 
      Left            =   9720
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   12
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_LicencaDeUso.frx":001C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_LicencaDeUso.frx":0470
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_LicencaDeUso.frx":0D54
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_LicencaDeUso.frx":11A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_LicencaDeUso.frx":15FC
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_LicencaDeUso.frx":1ED8
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_LicencaDeUso.frx":232C
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_LicencaDeUso.frx":2780
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_LicencaDeUso.frx":2BD4
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_LicencaDeUso.frx":3028
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_LicencaDeUso.frx":57DC
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_LicencaDeUso.frx":5C30
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Line LineLicenca 
      BorderColor     =   &H00E0E0E0&
      BorderWidth     =   2
      X1              =   120
      X2              =   6960
      Y1              =   2280
      Y2              =   2280
   End
   Begin VB.Label LabelLicencaDeUso 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Informe a data de liberação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   0
      Left            =   1440
      TabIndex        =   0
      Top             =   1200
      Width           =   3900
   End
End
Attribute VB_Name = "ToolsLicencaDeUso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub SDisparoButton(argIndex As Integer)
          Select Case argIndex
                    Case 0: SToSave
                    Case 1: SToExit
          End Select
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        Dim PathLicenca As String
        
        If MsgBox("Deseja realmente gravar a licença de uso ?", _
                  vbInformation + vbYesNo, _
                  "Pedido de gravação") = vbnot Then Exit Sub
                  
        Let PathLicenca = "C:\Windows\ADMGE32.ini"
        S_WriteINI PathLicenca, "RegisteredUser", "Expired", False
        S_WriteINI PathLicenca, "RegisteredUser", "DateExpired", F_EncryptText(actLicencaDeUso.Text, "Password")
        End

errGoSToSave:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToSave", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub actLicencaDeUso_Change()
          CommandLicenca(0).Enabled = Len(actLicencaDeUso.Text) > 0
End Sub

Private Sub CommandLicenca_Click(Index As Integer)
          SDisparoButton Index
End Sub

Private Sub CommandLicenca_KeyPress(Index As Integer, KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then SDisparoButton Index
End Sub

Private Sub CommandLicenca_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
          CommandLicenca(0).BackColor = RGB(154, 186, 189)
          CommandLicenca(1).BackColor = RGB(154, 186, 189)
          
          CommandLicenca(Index).BackColor = RGB(33, 192, 206)
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF7: If statStatus.Panels(3).Enabled Then SToSave
               Case vbKeyF9: If statStatus.Panels(4).Enabled Then SToExit
        End Select
End Sub

Private Sub Form_Load()
        S_Message "Acionando Janela de Licença..."
                  S_CentralizaWin HBSLoc, Me, 800
                  If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                  With mctopbannerLicenca
                        .BannerCaption = "Licenciamento."
                        .BannerDescription = "Para licenciar informe a nova data de Vencimento."
                 End With
                 Set mctopbannerLicenca.PictureBackground = piclogo.Picture
                  
           S_Message "Setar cores da janela"
                           Me.BackColor = RGB(133, 167, 170)
                           CommandLicenca(0).BackColor = RGB(154, 186, 189)
                           CommandLicenca(1).BackColor = RGB(154, 186, 189)
                  
           Show
           
           S_EndOFMessage
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          CommandLicenca(0).BackColor = RGB(154, 186, 189)
          CommandLicenca(1).BackColor = RGB(154, 186, 189)
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
End Sub

Private Sub tooButtom_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keySave": SToSave
        End Select
End Sub
