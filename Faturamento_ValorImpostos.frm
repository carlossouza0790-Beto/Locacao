VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form FaturamentoValorImpostos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Valores dos Impostos"
   ClientHeight    =   4590
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4785
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   4590
   ScaleWidth      =   4785
   Begin VB.Frame FrameReport 
      BackColor       =   &H00C0E0FF&
      Height          =   3615
      Index           =   0
      Left            =   75
      TabIndex        =   8
      Top             =   960
      Width           =   4695
      Begin VB.TextBox txtIDValores 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   40
         TabIndex        =   24
         Top             =   600
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox txtAutomatico 
         BackColor       =   &H000000C0&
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
         Left            =   120
         MaxLength       =   20
         TabIndex        =   23
         Top             =   240
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtCofins 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3090
         MaxLength       =   12
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         ToolTipText     =   "Valor da Aliquota de redução do IPI"
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox txtPis 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3090
         MaxLength       =   12
         ScrollBars      =   2  'Vertical
         TabIndex        =   2
         ToolTipText     =   "Valor da base de redução do IPI"
         Top             =   1320
         Width           =   1215
      End
      Begin VB.TextBox txtISS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3090
         MaxLength       =   12
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         ToolTipText     =   "Valor da aliquota de redução"
         Top             =   960
         Width           =   1215
      End
      Begin VB.TextBox txtIRRF 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3090
         MaxLength       =   12
         ScrollBars      =   2  'Vertical
         TabIndex        =   0
         ToolTipText     =   "Valor da base de redução."
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox txtCSLL 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3090
         MaxLength       =   12
         ScrollBars      =   2  'Vertical
         TabIndex        =   4
         ToolTipText     =   "Valor da Aliquota de redução do IPI"
         Top             =   2040
         Width           =   1215
      End
      Begin VB.TextBox txtINSS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3090
         MaxLength       =   12
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         ToolTipText     =   "Valor da Aliquota de redução do IPI"
         Top             =   2400
         Width           =   1215
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonReport 
         Height          =   555
         Index           =   1
         Left            =   1440
         TabIndex        =   6
         ToolTipText     =   "Sistema de pesquisa avançada..."
         Top             =   2880
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   979
         Caption         =   "&Gravar >>"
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
      Begin mccommandv102.mcroundbutton mcroundbuttonReport 
         Height          =   555
         Index           =   0
         Left            =   2940
         TabIndex        =   7
         ToolTipText     =   "Sair do Sistema de Pesquisa..."
         Top             =   2880
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   979
         Caption         =   "&Sair..."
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
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "IRRF:"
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
         Height          =   240
         Index           =   10
         Left            =   2490
         TabIndex        =   22
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   600
         Width           =   510
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "PIS:"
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
         Height          =   240
         Index           =   7
         Left            =   2640
         TabIndex        =   21
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   1320
         Width           =   360
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "INSS:"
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
         Height          =   240
         Index           =   15
         Left            =   2490
         TabIndex        =   20
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   2400
         Width           =   510
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "CSLL:"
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
         Height          =   240
         Index           =   14
         Left            =   2475
         TabIndex        =   19
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   2040
         Width           =   525
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cofins:"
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
         Height          =   240
         Index           =   13
         Left            =   2400
         TabIndex        =   18
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   1680
         Width           =   600
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "ISS:"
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
         Height          =   240
         Index           =   11
         Left            =   2640
         TabIndex        =   17
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   960
         Width           =   360
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Mínimo:"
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
         Height          =   240
         Index           =   6
         Left            =   3000
         TabIndex        =   16
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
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
         Height          =   240
         Index           =   0
         Left            =   4290
         TabIndex        =   15
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   600
         Width           =   180
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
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
         Height          =   240
         Index           =   1
         Left            =   4290
         TabIndex        =   14
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   960
         Width           =   180
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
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
         Height          =   240
         Index           =   2
         Left            =   4290
         TabIndex        =   13
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   1320
         Width           =   180
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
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
         Height          =   240
         Index           =   3
         Left            =   4290
         TabIndex        =   12
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   1680
         Width           =   180
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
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
         Height          =   240
         Index           =   4
         Left            =   4290
         TabIndex        =   11
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   2040
         Width           =   180
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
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
         Height          =   240
         Index           =   5
         Left            =   4290
         TabIndex        =   10
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   2400
         Width           =   180
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerToolsReport 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   4785
      _ExtentX        =   8440
      _ExtentY        =   1614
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
      Picture         =   "Faturamento_ValorImpostos.frx":0000
   End
End
Attribute VB_Name = "FaturamentoValorImpostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Rem ***
' 20/10/06 - Rogério - Diminuir a fonte do caption do banner
Rem ***

Option Explicit
Dim rstValores As New ADODB.Recordset
Dim SqlViewValores As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiValoresID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           ''on error GoTo 0
        Else
           ''on error GoTo errGoSToSave
        End If

        If MsgBox("Deseja alterar os valores de impostos?", vbInformation + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração") = vbNo Then
           Exit Sub
        End If
        
        S_Message "Gravando..."
                    With rstValores
                         !ID_Empresa = EmpresaID
                         !IRRF = CDbl(IIf(Trim(txtIRRF.Text) = vbNullString, "0", txtIRRF.Text))
                         !ISS = CDbl(IIf(Trim(txtISS.Text) = vbNullString, "0", txtISS.Text))
                         !PIS = CDbl(IIf(Trim(txtPis.Text) = vbNullString, "0", txtPis.Text))
                         !Cofins = CDbl(IIf(Trim(txtCofins.Text) = vbNullString, "0", txtCofins.Text))
                         !CSLL = CDbl(IIf(Trim(txtCSLL.Text) = vbNullString, "0", txtCSLL.Text))
                         !INSS = CDbl(IIf(Trim(txtINSS.Text) = vbNullString, "0", txtINSS.Text))
                         !DataCadastro = Date
                         .Update
                   End With
        
GoSToSave:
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

Private Sub SToLoad()
           If IniToEnvironmentTratamentoDeErros Then
              ''on error GoTo 0
           Else
               ''on error GoTo errGoSToLoad
           End If
        
        With rstValores
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
                        txtIRRF.Text = !IRRF
                        txtISS.Text = !ISS
                        txtPis.Text = !PIS
                        txtCofins.Text = !Cofins
                        txtCSLL.Text = !CSLL
                        txtINSS.Text = !INSS
        End With
        
GoSToLoad:
        S_EndOFMessage
        Exit Sub
        
errGoSToLoad:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
                  Case vbKeyF7: SToSave
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoForm_Load
        End If
        
        S_Message "Acionando Janela de Componente..."
                  Let VersaoWin = "V1.0.0.1 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "valores dos Impostos.", "Irrf, iss, pis etc...", False, False
                  Show
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Faturamento_ValoresImpostos") Then GoTo GoF_ResearchTables
                  Let SqlViewValores = "Select * " & _
                                       "From Faturamento_ValoresImpostos " & _
                                       "Where ((Faturamento_ValoresImpostos.FlagExclusao)=False)"
                                            
        S_Message "Abrindo o arquivo de Clientes..."
                  Set rstValores = CreateObject("ADODB.RecordSet")
                  Set rstValores.ActiveConnection = CnnConexao
                  rstValores.Open SqlViewValores, , adOpenKeyset, adCmdTable
        
        SToLoad
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            Exit Sub
            
errGoForm_Load:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
        
        rstValores.Close
        Set rstValores = Nothing
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub mcroundbuttonReport_Click(Index As Integer)
        Select Case Index
               Case 0: SToExit
               Case 1: SToSave
        End Select
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Valores..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstValores
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_Impostos=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If
                    
        S_EndOFMessage
End Sub

Private Sub txtCofins_GotFocus()
        With txtCofins
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCofins_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtCSLL.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCofins_LostFocus()
        txtCofins.BackColor = IniColorLostFocus
End Sub

Private Sub txtCSLL_GotFocus()
        With txtCSLL
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCSLL_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtINSS.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCSLL_LostFocus()
        txtCSLL.BackColor = IniColorLostFocus
End Sub

Private Sub txtINSS_GotFocus()
        With txtINSS
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtINSS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           mcroundbuttonReport(0).SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtINSS_LostFocus()
        txtINSS.BackColor = IniColorLostFocus
End Sub

Private Sub txtIRRF_GotFocus()
        With txtIRRF
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtIRRF_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtISS.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtIRRF_LostFocus()
        txtIRRF.BackColor = IniColorLostFocus
End Sub

Private Sub txtISS_GotFocus()
        With txtISS
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtISS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtPis.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtISS_LostFocus()
        txtISS.BackColor = IniColorLostFocus
End Sub

Private Sub txtPis_GotFocus()
        With txtPis
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPis_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtCofins.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtPis_LostFocus()
        txtPis.BackColor = IniColorLostFocus
End Sub
