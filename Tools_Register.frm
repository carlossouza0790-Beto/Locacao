VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Begin VB.Form ToolsRegister 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Registro do Sistema"
   ClientHeight    =   6435
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7320
   ControlBox      =   0   'False
   Icon            =   "Tools_Register.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6435
   ScaleWidth      =   7320
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   7320
      _ExtentX        =   12912
      _ExtentY        =   2064
      BackColor       =   14737632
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
      ForeColorDescription=   4210752
      Picture         =   "Tools_Register.frx":2D2A
   End
   Begin VB.CommandButton CommandRegistro 
      Caption         =   "&Cancelar"
      Height          =   495
      Index           =   1
      Left            =   5760
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   5880
      Width           =   1455
   End
   Begin VB.CommandButton CommandRegistro 
      Caption         =   "A&vançar >>"
      Enabled         =   0   'False
      Height          =   495
      Index           =   0
      Left            =   4100
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   5880
      Width           =   1455
   End
   Begin VB.OptionButton OptionRegistro 
      Caption         =   "&Não aceito o Contrato de Licença"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   1
      Left            =   120
      TabIndex        =   8
      Top             =   3840
      Value           =   -1  'True
      Width           =   4575
   End
   Begin VB.OptionButton OptionRegistro 
      Caption         =   "&Aceito o Contrato de Licença"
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
      Left            =   120
      TabIndex        =   7
      Top             =   3600
      Width           =   4575
   End
   Begin VB.ListBox ListRegistro 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2460
      ItemData        =   "Tools_Register.frx":2D46
      Left            =   120
      List            =   "Tools_Register.frx":2D48
      TabIndex        =   6
      Top             =   1080
      Width           =   7095
   End
   Begin VB.Frame FrameRegistro 
      Caption         =   "Digite a chave de registro do sistema localizado na capa do CD"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   120
      TabIndex        =   5
      Top             =   4320
      Width           =   7095
      Begin VB.TextBox txtChaveRegistro 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Index           =   0
         Left            =   1095
         MaxLength       =   8
         TabIndex        =   0
         Top             =   600
         Width           =   1095
      End
      Begin VB.TextBox txtChaveRegistro 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Index           =   2
         Left            =   3000
         MaxLength       =   4
         TabIndex        =   2
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox txtChaveRegistro 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Index           =   1
         Left            =   2280
         MaxLength       =   4
         TabIndex        =   1
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox txtChaveRegistro 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Index           =   3
         Left            =   3720
         MaxLength       =   4
         TabIndex        =   3
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox txtChaveRegistro 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         IMEMode         =   3  'DISABLE
         Index           =   4
         Left            =   4440
         MaxLength       =   12
         TabIndex        =   4
         Top             =   600
         Width           =   1575
      End
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00E0E0E0&
      BorderWidth     =   2
      X1              =   0
      X2              =   7320
      Y1              =   5760
      Y2              =   5760
   End
End
Attribute VB_Name = "ToolsRegister"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim fso As New FileSystemObject

Dim LetterValue As String
Dim CountAll As Integer
Dim ResultValue As Integer
Dim ValueLetter As Integer
Dim lFilled As Boolean
Dim PathFiles As String
Dim LinhaCarregada As String

Private Sub SLiberarSoftware()
          'verificando registro
          If txtChaveRegistro(0).Text <> Left$(GUI, 8) Then GoTo GoSLiberarSoftware
          If txtChaveRegistro(1).Text <> Mid$(GUI, 10, 4) Then GoTo GoSLiberarSoftware
          If txtChaveRegistro(2).Text <> Mid$(GUI, 15, 4) Then GoTo GoSLiberarSoftware
          If txtChaveRegistro(3).Text <> Mid$(GUI, 20, 4) Then GoTo GoSLiberarSoftware
          If txtChaveRegistro(4).Text <> Mid$(GUI, 25, 12) Then GoTo GoSLiberarSoftware
                
          SToSave
          pRegistoOk = True
          S_LockAccessUser pRegistoOk
          Let plOpenBase = pRegistoOk
         
          'Abrindo licença
          S_WriteINI PathFiles, "Key", "Register", F_EncryptText(txtChaveRegistro(0).Text, "Password")
          S_WriteINI PathFiles, "RegisteredUser", "Expired", False
          S_WriteINI PathFiles, "RegisteredUser", "DateExpired", F_EncryptText(CStr(Date + 60), "Password")

          MsgBox "Parabens !, Sua versão está devidamente registrada.   Bom Trabalho.", vbExclamation + vbOKOnly, "Registro Concluído."
          S_CreateIni
          Unload ToolsRegister
         
          S_EndOFMessage
          Exit Sub
         
GoSLiberarSoftware:
        S_ErroBox "Chave não confere", "Verifique novamente a chave", "Validação de Chave de Registro"
        txtChaveRegistro(0).SetFocus

         S_EndOFMessage
End Sub

Private Sub SDisparoButton(argIndex As Integer)
          Select Case argIndex
                    Case 0: SLiberarSoftware
                    Case 1: End
          End Select
End Sub

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

          'Register
          S_WriteINI PathFiles, "Key", "Register", F_EncryptText(txtChaveRegistro(0).Text, "Password")
          S_WriteINI PathFiles, "Key", "Register", F_EncryptText(txtChaveRegistro(1).Text, "Password")
          S_WriteINI PathFiles, "Key", "Register", F_EncryptText(txtChaveRegistro(2).Text, "Password")
          S_WriteINI PathFiles, "Key", "Register", F_EncryptText(txtChaveRegistro(3).Text, "Password")
          S_WriteINI PathFiles, "Key", "Register", F_EncryptText(txtChaveRegistro(4).Text, "Password")
          
          'SN
          S_WriteINI PathFiles, "SN", "Number", F_EncryptText(fso.GetDrive("C:").SerialNumber, "Password")
                
          S_EndOFMessage
          Exit Sub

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

Private Sub CommandRegistro_Click(Index As Integer)
          SDisparoButton Index
End Sub

Private Sub CommandRegistro_KeyPress(Index As Integer, KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then SDisparoButton Index
End Sub

Private Sub CommandRegistro_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
          CommandRegistro(0).BackColor = RGB(192, 223, 239)
          CommandRegistro(1).BackColor = RGB(192, 223, 239)
          
          CommandRegistro(Index).BackColor = RGB(255, 223, 85)
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
          KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoForm_Load
        End If
        
           S_Message "Acionando Janela de Registro..."
                            S_CenterFormsSon HBSLoc, Me, 800
                            Let PathFiles = "C:\Windows\ADMF32.ini"
                            S_Windows Me, "Licenciamento.", "Para licenciar o Faturamento for Windows, você deve aceitar o contrato.", False, False
                            
           S_Message "Setar cores da janela"
                           Me.BackColor = RGB(192, 223, 239)
                           OptionRegistro(0).BackColor = RGB(192, 223, 239)
                           OptionRegistro(1).BackColor = RGB(192, 223, 239)
                           FrameRegistro.BackColor = RGB(192, 223, 239)
                           
                           CommandRegistro(0).BackColor = RGB(192, 223, 239)
                           CommandRegistro(1).BackColor = RGB(192, 223, 239)
           Show
                           
           S_Message "Carregando arquivo de contrato"
                           'Verifica se o arquivo existe
                           If Dir$(App.Path & "\Contrato.txt") <> vbNullString Then
                              If FileLen(App.Path & "\Contrato.txt") = 0 Then
                                 S_Message "Arquivo de Contrato está em branco"
                              Else
                                  Open App.Path & "\Contrato.txt" For Input Lock Read As #1
                                  DoEvents
                                  Do While Not EOF(1)
                                              Line Input #1, LinhaCarregada
                                              
                                              ListRegistro.AddItem LinhaCarregada
                                  Loop
                                  Close #1
                              End If
                           End If
        
           S_Message "Verificando existencia da tabela"
                            If Dir(PathFiles) = vbNullString Then
                               txtChaveRegistro(0).Text = vbNullString
                               txtChaveRegistro(1).Text = vbNullString
                               txtChaveRegistro(2).Text = vbNullString
                               txtChaveRegistro(3).Text = vbNullString
                               txtChaveRegistro(4).Text = vbNullString
                            Else
                                 S_Message "Carregando registro..."
                                                txtChaveRegistro(0).Text = F_ReadINI(PathFiles, "Key", "Registrado")
                                                txtChaveRegistro(1).Text = F_ReadINI(PathFiles, "Key", "Registrado")
                                                txtChaveRegistro(2).Text = F_ReadINI(PathFiles, "Key", "Registrado")
                                                txtChaveRegistro(3).Text = F_ReadINI(PathFiles, "Key", "Registrado")
                                                txtChaveRegistro(4).Text = F_ReadINI(PathFiles, "Key", "Registrado")
                             End If
        
           S_EndOFMessage
           Exit Sub
           
errGoForm_Load:
        S_EndOFMessage
        
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          CommandRegistro(0).BackColor = RGB(192, 223, 239)
          CommandRegistro(1).BackColor = RGB(192, 223, 239)
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
           If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
End Sub

Private Sub OptionRegistro_Click(Index As Integer)
          OptionRegistro(0).FontBold = False
          OptionRegistro(1).FontBold = False
          
          OptionRegistro(Index).FontBold = True
          CommandRegistro(0).Enabled = OptionRegistro(0).Value
End Sub

Private Sub OptionRegistro_KeyPress(Index As Integer, KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             If CommandRegistro(0).Enabled Then
                CommandRegistro(0).SetFocus
             Else
                CommandRegistro(1).SetFocus
             End If
          End If
End Sub

Private Sub txtChaveRegistro_Change(Index As Integer)
          With txtChaveRegistro(Index)
                 If Len(.Text) = .MaxLength Then
                    If Index + 1 = txtChaveRegistro.Count Then
                       If CommandRegistro(0).Enabled Then
                          CommandRegistro(0).SetFocus
                       Else
                          OptionRegistro(1).SetFocus
                       End If
                    Else
                        txtChaveRegistro(Index + 1).SetFocus
                    End If
                 End If
          End With
End Sub

Private Sub txtChaveRegistro_GotFocus(Index As Integer)
          txtChaveRegistro(Index).SelLength = txtChaveRegistro(Index).MaxLength
          txtChaveRegistro(Index).BackColor = vbYellow
End Sub

Private Sub txtChaveRegistro_KeyPress(Index As Integer, KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             If Index + 1 = txtChaveRegistro.Count Then
                If CommandRegistro(0).Enabled Then
                   CommandRegistro(0).SetFocus
                Else
                    OptionRegistro(1).SetFocus
                End If
             Else
                 txtChaveRegistro(Index + 1).SetFocus
             End If
          End If
          
          S_EndOFMessage
End Sub

Private Sub txtChaveRegistro_LostFocus(Index As Integer)
          txtChaveRegistro(Index).BackColor = vbWhite
End Sub
