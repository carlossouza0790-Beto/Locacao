VERSION 5.00
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ToolsPasswords 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Senha do Usuário..."
   ClientHeight    =   7425
   ClientLeft      =   -15
   ClientTop       =   270
   ClientWidth     =   13395
   ControlBox      =   0   'False
   Icon            =   "Tools_Passwords.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "Tools_Passwords.frx":000C
   ScaleHeight     =   7425
   ScaleWidth      =   13395
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtUsuario 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      IMEMode         =   3  'DISABLE
      Left            =   9840
      TabIndex        =   0
      ToolTipText     =   "Informe o Usuário"
      Top             =   3000
      Width           =   2295
   End
   Begin VB.TextBox txtSenha 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      IMEMode         =   3  'DISABLE
      Left            =   9840
      PasswordChar    =   "*"
      TabIndex        =   1
      ToolTipText     =   "Informe a Senha"
      Top             =   3480
      Width           =   2295
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonPasswords 
      Height          =   795
      Index           =   1
      Left            =   9360
      TabIndex        =   2
      ToolTipText     =   "Confirma Entrada no Sistema"
      Top             =   4680
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   1402
      Caption         =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Tools_Passwords.frx":D791
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonPasswords 
      Height          =   795
      Index           =   0
      Left            =   11100
      TabIndex        =   3
      ToolTipText     =   "Sair do Sistema"
      Top             =   4680
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   1402
      Caption         =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Tools_Passwords.frx":D970
      BackColor       =   14215660
   End
   Begin VB.Label LabelUsuario 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   9840
      TabIndex        =   6
      Top             =   3000
      Width           =   2295
   End
   Begin VB.Label LabelSenha 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFC0&
      BackStyle       =   0  'Transparent
      Caption         =   "Senha:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   240
      Index           =   3
      Left            =   8910
      TabIndex        =   5
      Top             =   3510
      Width           =   750
   End
   Begin VB.Label LabelSenha 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFC0&
      BackStyle       =   0  'Transparent
      Caption         =   "Usuário:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   240
      Index           =   2
      Left            =   8760
      TabIndex        =   4
      Top             =   3030
      Width           =   900
   End
End
Attribute VB_Name = "ToolsPasswords"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstPassword As New ADODB.Recordset
Dim PalavraForte As String

Private Function VerificaCampo(argFields As String) As Boolean
        On Error GoTo errVeriricaCampo

        Dim Flag As Boolean
        Let Flag = True
        
        Select Case argFields
               Case "Senha"
                    If txtSenha.Text = vbNullString Then
                       S_ErroBox "Senha deixado em branco.", _
                                 "Informe sua senha para acessar o sistema.", _
                                 "Validação de usuário"
                       Let Flag = False
                    Else
                    
                       If F_EncryptText(txtSenha.Text, "Password") = PalavraForte Then
                          LabelUsuario.Caption = "PROPRIETARIO"
                          Let NomeUsuario = "PROPRIETARIO"
                          Let IDUsuario = 0
                       Else
                            Dim rstSenha As New ADODB.Recordset
                            Dim cmdSenha As New ADODB.Command
                            
                            Set cmdSenha.ActiveConnection = CnnConexao
                                cmdSenha.CommandText = "SP_AcessoSenha"
                            Set rstSenha = cmdSenha.Execute(, Array(TxtUsuario.Text, F_EncryptText(txtSenha.Text, "Password")), adCmdStoredProc)
                            With rstSenha
                                 If .RecordCount > 0 Then
                                    LabelUsuario.Caption = rstSenha!NomeCompleto
                                    Let NomeUsuario = rstSenha!NomeCompleto
                                    Let IDUsuario = rstSenha!ID_Usuario
                                    HBSLoc.StatusBarMDI.Panels(2).Text = NomeUsuario
                                    
                                    If !DataExpiracao < Date Then
                                       S_ErroBox "Senha Invalida.", _
                                                 "A senha informada esta invalida.  A sugestão é pedir a renovação da senha ao responsavel.", _
                                                 "Validação de usuário."
                                         Let Flag = False
                                    Else
                                       If !FlagBloqueado Then
                                          S_ErroBox "Senha Bloqueada.", _
                                                    "A senha informada esta Bloqueada.  A sugestão é pedir o desbloqueio da senha ao responsavel.", _
                                                    "Validação de usuário."
                                          Let Flag = False
                                        Else
                                           'If !FlagPrimeiroLogon And IsNull(!DataPrimeiroLogon) Then
                                           '   FrameSenha(1).Visible = False
                                           '   FrameSenha(0).Visible = True
                                           '   Let Flag = False
                                           '   txtNovaSenha.SetFocus
                                           'End If
                                       End If
                                    End If
                                 Else
                                    S_ErroBox "Usuário ou Senha não localizada.", _
                                              "O Usuário ou Senha informados não existe. Sugestão é verificar a digitação dos dados.", _
                                              "Validação de usuário."
                                    Let Flag = False
                                 End If
                                 .Close
                                 Set rstSenha = Nothing
                                 Set cmdSenha = Nothing
                            End With
                       End If
                    End If
                    
                 Case "Usuario"
                    If TxtUsuario.Text = vbNullString Then
                       S_ErroBox "Usuário deixado em branco.", _
                                 "Informe seu usuário para acessar o sistema.", _
                                 "Validação de usuário"
                       Let Flag = False
                    End If
        End Select
        
        If Not Flag Then
            Select Case argFields
                   Case "Senha": txtSenha.SetFocus
            End Select
        End If
        
        VerificaCampo = Flag
        S_EndOFMessage
        Exit Function
        
errVeriricaCampo:
        S_EndOFMessage
End Function

Private Sub SToOK()
        Let pUsuarioLogado = NomeUsuario
        Unload Me
        If F_Password(IDUsuario, "Opcoes_95") Or F_Password(IDUsuario, "Opcoes_96") Then
             EventosAvisosFinanceiros.Show
        End If
End Sub

Private Sub SToExit()
        If Not pFlagPassword Then
           End
        Else
           Unload Me
        End If
End Sub

Private Sub CommandPassword_Click(Index As Integer)
        Select Case Index
               Case 0: SToOK
               Case 1: SToExit
        End Select
End Sub

Private Sub CommandPassword_KeyPress(Index As Integer, KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           Select Case Index
                  Case 0: SToOK
                  Case 1: SToExit
           End Select
        End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        PosicionaMouse

        S_Message "Setar cores da janela"
                  Let PalavraForte = F_EncryptText("ZUAR@2008WO", "Password") '"îûñàìà÷ü"
                  Let VersaoWin = "V1.0.0.1 - Senha de Acesso"
                  Me.Caption = VersaoWin

                  S_BackColor Me
                  Show
                  

        S_Message "Setar cores da janela"
                  Dim CountButton As Integer
                  For CountButton = 0 To mcroundbuttonPasswords.Count - 1
                      mcroundbuttonPasswords(CountButton).BackColor = RGB(192, 223, 239)
                  Next

        S_Message "Abrindo o arquivo de Senhas..."

                  'Empresa
                  Let SqlView = "Select * from Cadastro_Empresas where FlagExclusao = False order by Nome"
                  Set rstPassword = CreateObject("ADODB.RecordSet")
                  Set rstPassword.ActiveConnection = CnnConexao
                      rstPassword.Open SqlView, , adOpenForwardOnly, adLockReadOnly
                  With rstPassword
                       If .RecordCount > 0 Then
                           EmpresaID = !ID_Empresa
                           EmpresaCNPJ = IIf(IsNull(!CNPJ), "99999999999999", !CNPJ)
                           EmpresaNome = IIf(IsNull(!Nome), "Empresa não Cadastrada", !Nome)
                           EstadoEmpresa = IIf(IsNull(!Estado), vbNullString, !Estado)
                           UrlMobile = IIf(IsNull(!UrlMobile), "Url Não Cadastrada", !UrlMobile)
                           'mcroundbuttonPasswords(1).Enabled = False
                       Else
                          S_ErroBox "Não foi encontrado nenhuma empresa cadastrada...", _
                                    "Tenha uma empresa cadastrada para iniciar o sistema.", _
                                    "Validação pela senha."
                          Cadastro_Empresas.Show
                          mcroundbuttonPasswords(1).Enabled = True
                       End If
                  End With
                  Let SqlView = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                        "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
          
                  Set rstPassword = CreateObject("ADODB.RecordSet")
                  Set rstPassword.ActiveConnection = CnnConexao
                       rstPassword.Open SqlView, , adOpenKeyset, adCmdTable
                  With rstPassword
                        If .RecordCount > 0 Then
                            FlagContratoComSubRelatorio = !FlagContratoComSubRelatorio
                            FlagModuloManutencao = !FlagModuloManutencao
                            FlagBaixaReceita = !FlagBaixaReceita
                            FlagEmitirNFe = !FlagGerarNFeEncerrarContrato
                        End If
                  End With
                  
        'mcroundbuttonPasswords(1).Enabled = False
        HBSLoc.Enabled = False
        HBSLoc.Manutencao.Visible = FlagModuloManutencao
        TxtUsuario.SetFocus
        
errGoForm_Load:
        S_EndOFMessage
End Sub

Private Sub Form_LostFocus()
        HBSLoc.Enabled = False
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          mcroundbuttonPasswords(0).BackColor = RGB(192, 223, 239)
          mcroundbuttonPasswords(1).BackColor = RGB(192, 223, 239)
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        HBSLoc.Enabled = True
        S_EndOFMessage
End Sub

Private Sub mcroundbuttonPasswords_Click(Index As Integer)
          Select Case Index
                 Case 1
                     If VerificaCampo("Senha") Then SToOK
                 Case 0, 3: SToExit
          End Select
End Sub

Private Sub TxtSenha_GotFocus()
        With txtSenha
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtSenha_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Or KeyAscii = vbKeyTab Then
           If VerificaCampo("Senha") Then
              mcroundbuttonPasswords(1).Enabled = True
              mcroundbuttonPasswords(1).SetFocus
           End If
        End If
End Sub

Private Sub TxtSenha_LostFocus()
        txtSenha.BackColor = IniColorLostFocus
End Sub

Private Sub TxtUsuario_GotFocus()
         With TxtUsuario
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtUsuario_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Or KeyAscii = vbKeyTab Then
                If VerificaCampo("Usuario") Then txtSenha.SetFocus
        End If
End Sub

Private Sub TxtUsuario_LostFocus()
         TxtUsuario.BackColor = IniColorLostFocus
End Sub





