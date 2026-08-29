VERSION 5.00
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form VendasClientesBloqueio 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Manutenção na Situação do Cliente."
   ClientHeight    =   5865
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9585
   Icon            =   "Vendas_ClientesBloqueio.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5865
   ScaleWidth      =   9585
   Begin VB.Frame FrameCliente 
      Height          =   5775
      Left            =   120
      TabIndex        =   2
      Top             =   0
      Width           =   9375
      Begin VB.TextBox txtMotivo 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   1260
         Left            =   720
         MaxLength       =   255
         MultiLine       =   -1  'True
         TabIndex        =   5
         ToolTipText     =   "Informe o motivo para Bloquear ou Desbloquear o cliente"
         Top             =   1440
         Width           =   7095
      End
      Begin SimpleCombo.Combo ComboCliente 
         Height          =   315
         Left            =   720
         TabIndex        =   0
         Top             =   480
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   556
         AutoDropDown    =   0   'False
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
      Begin SimpleCombo.Combo ComboSituacao 
         Height          =   315
         Left            =   4920
         TabIndex        =   1
         Top             =   480
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   556
         AutoDropDown    =   0   'False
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   0
         Left            =   5880
         TabIndex        =   7
         ToolTipText     =   "Sair do cadastro de cliente."
         Top             =   3600
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1720
         Caption         =   "Sair"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_ClientesBloqueio.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   1
         Left            =   3720
         TabIndex        =   8
         ToolTipText     =   "Encerrar o Contrato"
         Top             =   3600
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1720
         Caption         =   "Aplicar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_ClientesBloqueio.frx":0E91
         BackColor       =   14215660
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Motivo:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   1
         Left            =   720
         TabIndex        =   6
         Top             =   1200
         Width           =   750
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Situação:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   0
         Left            =   4920
         TabIndex        =   4
         Top             =   240
         Width           =   960
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   10
         Left            =   720
         TabIndex        =   3
         Top             =   240
         Width           =   765
      End
   End
End
Attribute VB_Name = "VendasClientesBloqueio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Function FBloqueio(argFields As String) As Boolean
        Dim Flag As Boolean
        Let Flag = True
        
        Select Case argFields
               Case "Cliente"
                    With comboCliente
                         If .id = 0 Then
                            S_ErroBox "Não foi informado o cliente.", _
                                      "Informe um cliente que deseja Bloquear ou DesBloquear...", _
                                      "Validação de campos."
                            Let Flag = False
                         End If
                    End With
               Case "Situacao"
                    With ComboSituacao
                         If .id = 0 Then
                            S_ErroBox "Não foi informada a Situação.", _
                                      "Informe uma Situação que deseja Bloquear ou DesBloquear...", _
                                      "Validação de campos."
                            Let Flag = False
                         End If
                    End With
             Case "Motivo"
                  With txtMotivo
                         If RTrim(.Text) = "Informe aqui o motivo" Or Len(Trim(.Text)) = 0 Then
                            S_ErroBox "Não foi informado o Motivo.", _
                                      "Informe o motivo para Bloquear ou DesBloquear este cliente...", _
                                      "Validação de campos."
                            Let Flag = False
                         End If
                    End With
        End Select
        
        If Not Flag Then
            Select Case argFields
                   Case "Cliente": comboCliente.SetFocus
                   Case "Situacao": ComboSituacao.SetFocus
                   Case "Motivo": txtMotivo.SetFocus
            End Select
        End If
        
        FBloqueio = Flag
End Function

Private Sub SToNew()
        comboCliente.id = 0
        ComboSituacao.id = 0
        txtMotivo.Text = "Informe aqui o motivo!"
End Sub

Private Sub SToStart()
        On Error GoTo GoSToStart
        
        S_Message "Consistência"
                  If Not FBloqueio("Cliente") Then GoTo GoSToStart
                  If Not FBloqueio("Situacao") Then GoTo GoSToStart
                  If Not FBloqueio("Motivo") Then GoTo GoSToStart
                  
        S_Message "Gravando histórico"
                  CnnConexao.Execute "Delete * from Vendas_SituacaoDoClientes where  ID_Cliente = " & comboCliente.id
        
                  CnnConexao.Execute ("Insert Into Vendas_SituacaoDoClientes(ID_Empresa, ID_Cliente, ID_Situacao, Motivo, DataCadastro) " & _
                                                                    "Values(" & EmpresaID & ", " & comboCliente.id & ", " & ComboSituacao.id & ", '" & txtMotivo.Text & "', '" & Date & "')")
                   CnnConexao.Execute ("Update Cadastro_Clientes " & _
                                      "Set Cadastro_Clientes.ID_Situacao=" & ComboSituacao.id & _
                                      " Where Cadastro_Clientes.ID_Cliente=" & comboCliente.id)
                                      
        MsgBox "Bloqueio/DesBloqueio efetuado com sucesso", vbOKOnly, "Bloqueio/DesBloqueio"
        
GoSToStart:
        S_EndOFMessage
End Sub

Private Sub SCombo()
        S_Message "Carregando Clientes..."
                  Dim rstCombo As New ADODB.Recordset
                  Dim cmdCombo As New ADODB.Command

                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroCliente_Code", "SPVendas_ReturnCadastroCliente")
                  Set rstCombo = cmdCombo.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                           comboCliente.DataArray = .GetRows(.RecordCount)
                           comboCliente.id = 1
                       End If
                       .Close
                       Set rstCombo = Nothing
                  End With
                  
        S_Message "Carregando Situação do Cliente..."
                  Let SqlView = "SPVendas_ReturnTabelaSituacaoCliente"
                  Set rstCombo = CreateObject("ADODB.RecordSet")
                  Set rstCombo.ActiveConnection = CnnConexao
                      rstCombo.Open SqlView, , adOpenForwardOnly, adLockReadOnly
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                           ComboSituacao.DataArray = .GetRows(.RecordCount)
                           ComboSituacao.id = 1
                       End If
                       .Close
                       Set rstCombo = Nothing
                  End With
                  
         S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub


Private Sub ComboCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FBloqueio("Cliente") Then ComboSituacao.SetFocus
        End If
End Sub

Private Sub ComboSituacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FBloqueio("Situacao") Then txtMotivo.SetFocus
        End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyEscape: SToExit
               Case vbKeyF7: SToStart
               Case vbKeyF8: SToNew
        End Select
End Sub

Private Sub Form_Load()
       
        On Error GoTo errGoForm_Load
        S_CenterFormsSon HBSLoc, Me, 800
        S_BackColor Me
        Show
        If Not F_ResearchTables("Cadastro_Clientes") Then GoTo GoF_ResearchTables
        If Not F_ResearchTables("Vendas_SituacaoDoClientes") Then GoTo GoF_ResearchTables
        SCombo

errGoForm_Load:
        S_EndOFMessage
        Exit Sub
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
               Case 0: SToExit
               Case 1: SToStart
        End Select
End Sub

Private Sub txtMotivo_GotFocus()
        With txtMotivo
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtMotivo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
End Sub

Private Sub txtMotivo_LostFocus()
        txtMotivo.BackColor = IniColorLostFocus
End Sub
