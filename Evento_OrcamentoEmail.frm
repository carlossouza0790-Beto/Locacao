VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Begin VB.Form EventoOrcamentoEmail 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Envio de Orçamento por e-Mail"
   ClientHeight    =   5910
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8565
   Icon            =   "Evento_OrcamentoEmail.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5910
   ScaleWidth      =   8565
   Begin VB.CommandButton CommandEmail 
      Caption         =   "&Enviar >>"
      Height          =   495
      Index           =   1
      Left            =   5520
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Sai gravando as alterações feitas."
      Top             =   5400
      Width           =   1455
   End
   Begin VB.Frame FrameEmail 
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
      Height          =   4380
      Index           =   0
      Left            =   20
      TabIndex        =   3
      Top             =   960
      Width           =   8535
      Begin MSWinsockLib.Winsock WinsockServicoDeEnvio 
         Left            =   240
         Top             =   1440
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   393216
      End
      Begin VB.Frame FrameEmail 
         Caption         =   "Assunto:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         Index           =   3
         Left            =   1200
         TabIndex        =   15
         Top             =   2880
         Width           =   6615
         Begin VB.TextBox txtAssunto 
            Height          =   1155
            Left            =   120
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   16
            Top             =   240
            Width           =   6375
         End
      End
      Begin VB.Frame FrameEmail 
         Caption         =   "Destinatário:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1215
         Index           =   2
         Left            =   1200
         TabIndex        =   9
         Top             =   1560
         Width           =   6615
         Begin VB.TextBox txtNomeDestinatario 
            Height          =   315
            Left            =   840
            MaxLength       =   50
            TabIndex        =   11
            Top             =   360
            Width           =   5655
         End
         Begin VB.TextBox txtEmailDestinatario 
            Height          =   315
            Left            =   840
            MaxLength       =   50
            TabIndex        =   10
            Top             =   720
            Width           =   5655
         End
         Begin VB.Label LabelEmail 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Nome:"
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
            Index           =   3
            Left            =   120
            TabIndex        =   13
            Top             =   360
            Width           =   600
         End
         Begin VB.Label LabelEmail 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "e-Mail"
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
            Index           =   2
            Left            =   120
            TabIndex        =   12
            Top             =   720
            Width           =   555
         End
      End
      Begin VB.Frame FrameEmail 
         Caption         =   "Remetente:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1215
         Index           =   1
         Left            =   1200
         TabIndex        =   4
         Top             =   240
         Width           =   6615
         Begin VB.TextBox txtEmailRemetente 
            Height          =   315
            Left            =   840
            MaxLength       =   50
            TabIndex        =   8
            Top             =   720
            Width           =   5655
         End
         Begin VB.TextBox txtNomeRemetente 
            Height          =   315
            Left            =   840
            MaxLength       =   50
            TabIndex        =   6
            Top             =   360
            Width           =   5655
         End
         Begin VB.Label LabelEmail 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "e-Mail"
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
            Left            =   120
            TabIndex        =   7
            Top             =   720
            Width           =   555
         End
         Begin VB.Label LabelEmail 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Nome:"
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
            TabIndex        =   5
            Top             =   360
            Width           =   600
         End
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Index           =   4
         Left            =   120
         TabIndex        =   14
         Top             =   480
         Width           =   930
      End
      Begin VB.Image ImageEmail 
         Height          =   480
         Left            =   7920
         Picture         =   "Evento_OrcamentoEmail.frx":08CA
         Top             =   240
         Width           =   480
      End
   End
   Begin VB.CommandButton CommandEmail 
      Caption         =   "&Sair"
      Height          =   495
      Index           =   0
      Left            =   7080
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Sai gravando as alterações feitas."
      Top             =   5400
      Width           =   1455
   End
   Begin VB.PictureBox piclogo 
      Height          =   375
      Left            =   120
      Picture         =   "Evento_OrcamentoEmail.frx":1194
      ScaleHeight     =   315
      ScaleWidth      =   675
      TabIndex        =   0
      Top             =   840
      Visible         =   0   'False
      Width           =   735
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   8565
      _ExtentX        =   15108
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
      Picture         =   "Evento_OrcamentoEmail.frx":219DE
   End
   Begin VB.Label LabelStatus 
      BackStyle       =   0  'Transparent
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
      Left            =   120
      TabIndex        =   18
      Top             =   5520
      Width           =   5205
   End
End
Attribute VB_Name = "EventoOrcamentoEmail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Rem ***
' 20/10/06 - Rogério - Diminuir a fonte do caption do banner
Rem ***

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SRecebeDados()
        Resposta = inDaDos
        inDaDos = vbNullString
        inder = False
        temp = Split(Resposta, " ")
End Sub

Private Sub SVerificaStatus()
        While Not inder
              If WinsockServicoDeEnvio.State = sckClosed Then Exit Sub
              DoEvents
        Wend
End Sub

Private Sub SToEnviar()
        S_Message "Consistindo os campos..."
                  If txtNomeDestinatario.Text = vbNullString Then
                     S_ErroBox "Não foi informado o nome do destinatário", _
                               "Informe o nome do destinario.", _
                               "Validação de dados - Nome Destinatário"
                     txtNomeDestinatario.SetFocus
                     Exit Sub
                  End If
                  
                  If txtEmailDestinatario.Text = vbNullString Then
                     S_ErroBox "Não foi informado o e-mail do destinatário", _
                               "Informe o e-mail do destinatário.", _
                               "Validação de dados - e-Mail do Destinatário"
                     txtEmailDestinatario.SetFocus
                     Exit Sub
                  ElseIf Is_Email(txtEmailDestinatario.Text) Then
                        S_ErroBox "e-Mail informado tem o seu formato invalido.", _
                                  "Verifique a formação do e-mail, digite novamente.", _
                                  "Validação de dados - e-Mail do Destinatário."
                        txtEmailDestinatario.SetFocus
                        Exit Sub
                  End If
  
                  If txtNomeRemetente.Text = vbNullString Then
                     S_ErroBox "Não foi informado o nome do remetente", _
                               "Informe o nome do remetente.", _
                               "Validação de dados - Nome Remetente"
                     txtNomeRemetente.SetFocus
                     Exit Sub
                  End If
                  
                  If txtEmailRemetente.Text = vbNullString Then
                     S_ErroBox "Não foi informado o e-mail do remetente", _
                               "Informe o e-mail do remetente.", _
                               "Validação de dados - e-Mail do Remetente"
                     txtEmailDestinatario.SetFocus
                     Exit Sub
                  ElseIf Is_Email(txtEmailRemetente.Text) Then
                        S_ErroBox "e-Mail informado tem o seu formato invalido.", _
                                  "Verifique a formação do e-mail, digite novamente.", _
                                  "Validação de dados - e-Mail do Remetente"
                        txtEmailDestinatario.SetFocus
                        Exit Sub
                  End If
                  
        LabelStatus.Caption = "Conectando ..."
        WinsockServicoDeEnvio.Connect InieMailServiceEmail, InieMailDoorEmail
End Sub

Private Sub CommandEmail_Click(Index As Integer)
        Select Case Index
               Case 0: SToExit
               Case 1: SToEnviar
        End Select
End Sub

Private Sub Form_Load()
'        On Error GoTo errEmail
        
        Let VersaoWin = "V1.0.0.1 - Envio de Orçamento por e-Mail"
        S_Message "Acionando envio de de e-Mail..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "e-mail.", "Envio do Orçamento via e-Mail.", False, False
                  S_BackColor Me
                  Show
          
          S_EndOFMessage
          Exit Sub
        
errConfiguracoes:
          Resume Next

End Sub

Private Sub WinsockServicoDeEnvio_Connect()
        'envia email
        'WinsockServicoDeEnvio.sendata "Email de :<" & txtNomeRemetente.Text & ">" & vbCrLf
        DoEvents

        SVerificaStatus
        'recebe_dados

'        If Not Val(temp(0)) = 250 Then
'           S_ErroBox "Ocorreu o seguinte erro no servidor : " & vbCrLf + Resposta
'           Conexao False
'        End If
'
'        WinsockServicoDeEnvio.SendData "Para : <" & txtNomeDestinatario.Text & vbCrLf
'        DoEvents
'
'        SVerificaStatus
'        SRecebeDados
'
'        If Not Val(temp(0)) = 250 Then
'           S_ErroBox "Ocorreu o seguinte erro no servidor : " & vbCrLf + Resposta
'           Conexao False
'        End If
'
'        WinsockServicoDeEnvio.SendData "Dados " & vbCrLf
'        DoEvents
'
'        SVerificaStatus
'        SRecebeDados
'
'        If Not Val(temp(0)) = 354 Then
'           MsgBox "Ocorreu o seguinte erro no servidor : " & vbCrLf + Resposta
'           Conexao False
'        End If
'
'        LabelStatus.Caption = "Enviando Email..."
'
'        WinsockServicoDeEnvio.SendData "De : <" & txtNomeRemetente.Text & ">" & vbCrLf & _
'                                       "Para : " & txtNomeDestinatario.Text * vbCrLf & _
'                                       "Mailer: JcmSoft" & vbCrLf & _
'                                       "Mime-Version: 1.0" & vbCrLf & _
'                                       "Content-Type:text/html" & "charset=us-ascii" & vbCrLf & vbCrLf & txtAssunto
'
'        WinsockServicoDeEnvio.SendData vbCrLf & "." & vbCrLf
'        DoEvents
'
'        SVerificaStatus
'        SRecebeDados
'
'        If Not Val(temp(0)) = 250 Then
'           S_ErroBox "Ocorreu o seguinte erro no servidor : " & vbCrLf + Resposta
'           Conexao False
'        End If
'
'        WinsockServicoDeEnvio.SendData "QUIT"
        MsgBox "Mensagem enviada com sucesso ", vbInformation, "Envia E-mail"
End Sub

Private Sub WinsockServicoDeEnvio_DataArrival(ByVal bytesTotal As Long)
        Dim Dados As String

'        WinsockServicoDeEnvio.GetData Dados, vbString
'        inDaDos = inDaDos & Dados
'        If strcmp(Right$(inDaDos, 2), vbCrLf) = 0 Then inder = True
End Sub

Private Sub WinsockServicoDeEnvio_Error(ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
        If Not Number = sckSuccess Then
            MsgBox Err.Description
            Conexao = True
        End If
End Sub
