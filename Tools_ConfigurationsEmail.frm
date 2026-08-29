VERSION 5.00
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ToolsConfigurationsEmail 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Configurações de e-Mail..."
   ClientHeight    =   5745
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10050
   Icon            =   "Tools_ConfigurationsEmail.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5745
   ScaleWidth      =   10050
   Begin VB.Frame FrameConfiguracoes 
      Caption         =   "e-Email"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808000&
      Height          =   3780
      Index           =   2
      Left            =   120
      TabIndex        =   5
      Top             =   1200
      Width           =   9855
      Begin VB.Frame fraConfiguracoes 
         Caption         =   "Informe os paramêtros para abertura do e-mail"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   1455
         Index           =   20
         Left            =   1800
         TabIndex        =   9
         Top             =   600
         Width           =   7695
         Begin VB.TextBox txtServiceInternet 
            Height          =   315
            Left            =   3360
            MaxLength       =   50
            TabIndex        =   2
            Top             =   1080
            Width           =   4185
         End
         Begin SimpleCombo.Combo ComboServicoDeInternet 
            Height          =   315
            Left            =   3360
            TabIndex        =   0
            ToolTipText     =   "Informe o serviço de internet que deseja utilizar."
            Top             =   360
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            AutoDropDown    =   -1  'True
            Text            =   "Escolha aqui o serviço de internet..."
            BeginProperty ComboFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ListComboWidth  =   0
         End
         Begin VB.TextBox txtPorta 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00F0F0F0&
            Height          =   315
            Left            =   3360
            Locked          =   -1  'True
            MaxLength       =   5
            TabIndex        =   1
            Text            =   "00"
            ToolTipText     =   "Informe a porta de saída de arquivo do SMTP"
            Top             =   720
            Width           =   1305
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Serviço de Internet:"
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
            Index           =   1
            Left            =   1560
            TabIndex        =   13
            Top             =   1080
            Width           =   1710
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Protocolo de Internet:"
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
            Left            =   1365
            TabIndex        =   11
            Top             =   360
            Width           =   1890
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Porta:"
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
            Left            =   2730
            TabIndex        =   10
            Top             =   720
            Width           =   525
         End
      End
      Begin VB.Frame fraConfiguracoes 
         Caption         =   "Informe os paramêtros para autenticar os e-mails"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   1215
         Index           =   21
         Left            =   1800
         TabIndex        =   6
         Top             =   2280
         Width           =   7695
         Begin VB.TextBox TxtSenha 
            Height          =   315
            IMEMode         =   3  'DISABLE
            Left            =   3360
            MaxLength       =   20
            PasswordChar    =   "*"
            TabIndex        =   4
            Top             =   720
            Width           =   1305
         End
         Begin VB.TextBox TxtUsuario 
            Height          =   315
            Left            =   3360
            MaxLength       =   30
            TabIndex        =   3
            Top             =   360
            Width           =   4185
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Senha:"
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
            Left            =   2505
            TabIndex        =   8
            Top             =   720
            Width           =   630
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Usuário:"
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
            Left            =   2505
            TabIndex        =   7
            Top             =   360
            Width           =   750
         End
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   1170
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   10050
      _ExtentX        =   17727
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
      Picture         =   "Tools_ConfigurationsEmail.frx":030A
   End
   Begin mccommandv102.mcroundbutton mcroundbutton 
      Height          =   495
      Left            =   8520
      TabIndex        =   14
      Top             =   5160
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   873
      Caption         =   "Grava e &Sair >>"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   14215660
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00E0E0E0&
      BorderWidth     =   2
      X1              =   0
      X2              =   9960
      Y1              =   5040
      Y2              =   5040
   End
End
Attribute VB_Name = "ToolsConfigurationsEmail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Rem ***
' 20/10/06 - Rogério - Diminuir a fonte do caption do banner
Rem ***

Option Explicit
'Dim lLoadAlinea As Boolean

Dim GoNow As Boolean

Dim CountAll As Integer
Dim Controles As Control

'Dim HeWasRecorded As Boolean
'Dim FlagBancoDeDados As Boolean
'Dim FlagConfig As Boolean
'Dim LiFormaPagamentoID As ListItem

Dim VersaoWin As String

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SToReport()
        Dim OldFont
        Dim LineString As String
        Dim InitialPage
        Dim EndPage
        Dim NumberCopy
        
        If MsgBox("A impressão é direta na impressora" & vbCrLf & "Deseja imprimir mesmo assim ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Impressão direta...") Then
                      
           OldFont = Printer.FontName   ' Preserva a fonte original.
           Printer.FontName = "Times New Roman"
           Printer.FontSize = 12
           
           With HBSLoc.diaCaminhos
                  .ShowPrinter
                  InitialPage = .FromPage
                  EndPage = .ToPage
                  NumberCopy = .Copies
           End With
           For CountAll = 1 To NumberCopy
               Printer.Print "ARQUIVO DE CONFIGURAÇÃO"
               Printer.Print "Data: " & Format(Date, cMaskDateFour) & " - " & Time
               Printer.Print String(20, "-")
               
               Open (App.Path & "\Inicializador.ini") For Input As #1
               Do While Not EOF(1)
                           Line Input #1, LineString
                           Printer.Print LineString
              Loop
              Printer.Print String(20, "-")
              Printer.Print "Metalurgica Reisam"
              Printer.EndDoc
              Close #1
           Next
           
           MsgBox "Impressão terminada...", vbOKOnly, "Impressão."
        End If
End Sub

Private Sub SToNew()
          If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
          Else
             On Error GoTo errGoSToNew
          End If
        
          ComboServicoDeInternet.ID = 0
          txtPorta.Text = vbNullString
          TxtUsuario.Text = vbNullString
          TxtSenha.Text = vbNullString
          
          S_EndOFMessage
          Exit Sub
          
errGoSToNew:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToNew", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SQualifyingColors()
        For Each Controles In Me.Controls
             If TypeOf Controles Is CheckBox Then
                If Controles.Value Then
                   Controles.ForeColor = &HFF0000
                Else
                   Controles.ForeColor = &H800000
                End If
            End If
        Next
End Sub

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        'Email
        S_WriteINI App.Path & "\Inicializador.ini", "Email", "ExitEmail", ComboServicoDeInternet.ID
        S_WriteINI App.Path & "\Inicializador.ini", "Email", "DoorEmail", txtPorta.Text
        S_WriteINI App.Path & "\Inicializador.ini", "Email", "ServiceEmail", txtServiceInternet.Text
        S_WriteINI App.Path & "\Inicializador.ini", "Email", "UserName", TxtUsuario.Text
        S_WriteINI App.Path & "\Inicializador.ini", "Email", "PasswordEmail", F_EncryptText(TxtSenha.Text, "PassWord")
        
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

Private Sub SConfiguracoes()
        On Error GoTo errSConfiguracoes
        
        'Parameters
        ComboServicoDeInternet.ID = F_ReadINI(App.Path & "\Inicializador.ini", "Email", "ExitEmail")
        txtPorta.Text = Val(F_ReadINI(App.Path & "\Inicializador.ini", "Email", "DoorEmail"))
        txtServiceInternet.Text = Val(F_ReadINI(App.Path & "\Inicializador.ini", "Email", "ServiceEmail"))
        TxtUsuario.Text = F_ReadINI(App.Path & "\Inicializador.ini", "Email", "UserName")
        
        Let GoNow = False
        Exit Sub
        
errSConfiguracoes:
        Resume Next
End Sub

Private Sub ComboServicoDeInternet_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtPorta.SetFocus
End Sub

Private Sub ComboServicoDeInternet_LostFocus()
        With ComboServicoDeInternet
             If .ID > 0 Then txtPorta.Text = .Column(2)
        End With
End Sub

Private Sub CommandEmail_Click()
        SToExit
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: SToReport
               Case vbKeyF7:  SToSave
               Case vbKeyF8:  SToNew
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
'        On Error GoTo errConfiguracoes
        
        Let VersaoWin = "V1.0.0.1 - Configurações de e-Mail"
        S_Message "Acionando Configurações de e-Mail..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Configuração de e-mail.", "Configura saída, porta, senha e usuário para envio de e-mail.", False, False
                  Show
          
          S_Message "Configurando ajuda de campo..."
                    If IniToShowHelpFields Then
                       ComboServicoDeInternet.Text = "Escolha aqui o serviço de internet que deseja usar..."
                    Else
                       SToNew
                    End If
                    
          S_Message "Verificando se existe arquivo..."
                    If Not F_ResearchTables("SystemTabelaCbo_ServicoDeInternet") Then GoTo GoF_ResearchTables
                  
          S_Message "Carregando combo..."
                  Dim rstComboServicoDeInternet As New ADODB.Recordset
                  Dim SqlViewServicoDeInternet As String
                  
                  Let SqlViewServicoDeInternet = "SystemTabelaCbo_ServicoDeInternet"
                  Set rstComboServicoDeInternet = CreateObject("ADODB.RecordSet")
                  Set rstComboServicoDeInternet.ActiveConnection = CnnConexao
                  rstComboServicoDeInternet.Open SqlViewServicoDeInternet, , adOpenForwardOnly, adLockReadOnly
                  With rstComboServicoDeInternet
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboServicoDeInternet.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstComboServicoDeInternet = Nothing
                  End With
          
          If Dir(App.Path & "\Inicializador.ini") <> Empty Then
             SConfiguracoes
          Else
             SToSave
          End If
        
          SQualifyingColors

          S_EndOFMessage
          Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            Exit Sub
        
errConfiguracoes:
          Resume Next
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        
        'defining auto writing
        If GoNow Then
           If MsgBox("Deseja gravar as configurações feitas ?", _
                         vbExclamation + vbYesNo, _
                         "Pedido de Gravação...") = vbYes Then SToSave
        End If
        S_ErroBox "Houve Atualização no arquivo de Inicialização...", _
                      "Passará a vigorar para todo o sistema do ponto em que esta parado na tela...", _
                      "Atualização do Sistema..."
        S_LoadINI
End Sub

Private Sub tooConfiguracao_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyPrinter": SToReport
               Case "keySave": SToSave
               Case "keyNew": SToNew
               Case "keyToLeave": SToExit
        End Select
End Sub

Private Sub mcroundbutton_Click()
        SToExit
End Sub

Private Sub txtPorta_GotFocus()
          txtPorta.SelLength = txtPorta.MaxLength
          txtPorta.BackColor = IniColorGoFocus
End Sub

Private Sub txtPorta_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
              txtServiceInternet.SetFocus
          ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtPorta_LostFocus()
          txtPorta.BackColor = IniColorLostFocus
End Sub

Private Sub TxtSenha_GotFocus()
         TxtSenha.SelLength = TxtSenha.MaxLength
         TxtSenha.BackColor = IniColorGoFocus
End Sub

Private Sub txtSenha_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave
End Sub

Private Sub TxtSenha_LostFocus()
        TxtSenha.BackColor = IniColorLostFocus
End Sub

Private Sub txtServiceInternet_GotFocus()
        With txtServiceInternet
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtServiceInternet_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtUsuario.SetFocus
End Sub

Private Sub txtServiceInternet_LostFocus()
        txtServiceInternet.BackColor = IniColorLostFocus
End Sub

Private Sub TxtUsuario_GotFocus()
         TxtUsuario.SelLength = TxtUsuario.MaxLength
         TxtUsuario.BackColor = IniColorGoFocus
End Sub

Private Sub TxtUsuario_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtSenha.SetFocus
End Sub

Private Sub TxtUsuario_LostFocus()
        TxtUsuario.BackColor = IniColorLostFocus
End Sub
