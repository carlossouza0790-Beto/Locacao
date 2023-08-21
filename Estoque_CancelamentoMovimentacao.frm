VERSION 5.00
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form EstoqueCancelamentoMovimentacao 
   Caption         =   "Cancelamento de Movimentação Manual ao Estoque"
   ClientHeight    =   4560
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7110
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   4560
   ScaleWidth      =   7110
   Begin VB.Frame FrameCliente 
      Height          =   2895
      Left            =   120
      TabIndex        =   5
      Top             =   960
      Width           =   6975
      Begin VB.TextBox vrtDescricao 
         Height          =   315
         Left            =   3360
         MaxLength       =   50
         TabIndex        =   2
         Top             =   600
         Width           =   3495
      End
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         BackColor       =   &H0000C0C0&
         Height          =   300
         Index           =   0
         Left            =   3000
         Picture         =   "Estoque_CancelamentoMovimentacao.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   600
         Width           =   375
      End
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         BackColor       =   &H0000C0C0&
         Height          =   300
         Index           =   1
         Left            =   6480
         Picture         =   "Estoque_CancelamentoMovimentacao.frx":1CFA
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox txtQuantidade 
         Height          =   315
         Left            =   1920
         MaxLength       =   5
         TabIndex        =   3
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox txtProduto 
         Height          =   315
         Left            =   1920
         MaxLength       =   10
         TabIndex        =   1
         Top             =   600
         Width           =   1095
      End
      Begin VB.TextBox txtMotivo 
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
         Height          =   1380
         Left            =   120
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   6
         Text            =   "Estoque_CancelamentoMovimentacao.frx":39F4
         Top             =   1320
         Width           =   6735
      End
      Begin SimpleCombo.Combo ComboLocalEstoque 
         Height          =   315
         Left            =   1920
         TabIndex        =   0
         Top             =   240
         Width           =   4575
         _ExtentX        =   8070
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
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Quantidade:"
         BeginProperty Font 
            Name            =   "Verdana"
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
         Left            =   690
         TabIndex        =   12
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Local de Estoque:"
         BeginProperty Font 
            Name            =   "Verdana"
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
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   1785
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Produto:"
         BeginProperty Font 
            Name            =   "Verdana"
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
         Left            =   1050
         TabIndex        =   7
         Top             =   600
         Width           =   855
      End
   End
   Begin VB.PictureBox piclogo 
      Height          =   375
      Left            =   120
      Picture         =   "Estoque_CancelamentoMovimentacao.frx":3A0C
      ScaleHeight     =   315
      ScaleWidth      =   675
      TabIndex        =   4
      Top             =   840
      Visible         =   0   'False
      Width           =   735
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonReport 
      Height          =   555
      Index           =   1
      Left            =   4080
      TabIndex        =   9
      ToolTipText     =   "Sistema de pesquisa avançada..."
      Top             =   3960
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   979
      Caption         =   "&Aplicar >>"
      Enabled         =   0   'False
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
      ForeColor       =   15202555
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonReport 
      Height          =   555
      Index           =   0
      Left            =   5580
      TabIndex        =   10
      ToolTipText     =   "Sair do Sistema de Pesquisa..."
      Top             =   3960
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
   Begin prjmctopbanner.mctopbanner mctopbannerToolsReport 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   7110
      _ExtentX        =   12541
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
      Picture         =   "Estoque_CancelamentoMovimentacao.frx":24256
   End
End
Attribute VB_Name = "EstoqueCancelamentoMovimentacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Rem ***
''
'Rem ***
'
'Option Explicit
'Dim rstCancelamento As New ADODB.Recordset
'Dim SqlCancelamento As String
'Dim VersaoWin As String
'
'Private Function FCancelamento(argFields As String) As Boolean
'        Dim Flag As Boolean
'        Let Flag = True
'
'        Select Case argFields
'               Case "Local"
'                    With ComboLocalEstoque
'                         If .ID = 0 Then
'                            S_ErroBox "Não foi informado o Local de estoque.", _
'                                      "Informe o Estoque que deseja aplicar o cancelamento.", _
'                                      "Validação de campos."
'                            Let Flag = False
'                         End If
'                    End With
'               Case "Produto"
'                    With txtProduto
'                         If Trim(.Text) = vbNullString Then
'                            S_ErroBox "Não foi informado o Produto.", _
'                                      "Informe um o produto que vai ser cancelada a movimentação manual.", _
'                                      "Validação de campos."
'                            Let Flag = False
'                         End If
'                    End With
'               Case "Quantidade"
'                    With txtQuantidade
'                         If Trim(.Text) = vbNullString Then
'                            S_ErroBox "Não foi informada a quantidade.", _
'                                      "Informe uma quantidade que deve ser cancelada na movimentação manual.", _
'                                      "Validação de campos."
'                            Let Flag = False
'                         End If
'                    End With
'               Case "Motivo"
'                    With txtMotivo
'                         If Trim(.Text) = vbNullString Then
'                            S_ErroBox "Não foi informado o motivo.", _
'                                      "Informe o motivo do cancelamento da movimentação.", _
'                                      "Validação de campos."
'                            Let Flag = False
'                         End If
'                    End With
'        End Select
'
'        If Not Flag Then
'            Select Case argFields
'                   Case "Local": ComboLocalEstoque.SetFocus
'                   Case "Produto": txtProduto.SetFocus
'                   Case "Quantidade": txtQuantidade.SetFocus
'            End Select
'        End If
'
'        FBloqueio = Flag
'End Function
'
'Private Sub SToNew()
'        vrtIDProduto.Text = vbNullString
'        ComboLocalEstoque.ID = 0
'        txtProduto.Text = vbNullString
'        vrtDescricao.Text = vbNullString
'        txtQuantidade.Text = 0
'        txtMotivo.Text = "Informe aqui o motivo!"
'End Sub
'
Private Sub SCombo()
        S_Message "Carregando Local de estoque..."
                  Dim cmdLocal As New ADODB.Command
                  Dim rstLocal As New ADODB.Recordset

                  Set cmdLocal.ActiveConnection = CnnConexao
                      cmdLocal.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnLocalEstoque_Code", "SPVendas_ReturnLocalEstoque")
                  Set rstLocal = cmdLocal.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstLocal
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboLocalEstoque.DataArray = .GetRows(.RecordCount)
                       End If
                       rstLocal.Close
                       Set rstLocal = Nothing
                       Set cmdLocal = Nothing
                  End With

         S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

'Private Sub ComboLocalEstoque_GotFocus()
'        mcroundbuttonReport(1).Enabled = True
'End Sub
'
'Private Sub ComboLocalEstoque_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FBloqueio("Local") Then txtProduto.SetFocus
'        End If
'End Sub
'
'Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
'        Select Case KeyCode
'               Case vbKeyEscape: SToExit
'               Case vbKeyF7: SToStart
'               Case vbKeyF8: SToNew
'        End Select
'End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoForm_Load
        End If

        S_Message "Acionando Janela..."
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Cancelamento de Movimentação Manual ao Estoque.", "Efetue aqui o cancelamento de Movimentação Manual.", False, False
                  vrtDescricao.BackColor = RGB(192, 223, 239)
                  Show

        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Estoque_Estoque") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Estoque_ControleDeEstoque") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Estoque_CancelamentoMovimentacao") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlCancelamento = "Select * " & _
                                       "From Estoque_CancelamentoMovimentacao " & _
                                       "Where (((Estoque_CancelamentoMovimentacao.FlagExclusao)=False) and ((Estoque_CancelamentoMovimentacao.ID_Empresa)=" & EmpresaID & "))"

        S_Message "Abrindo o arquivo de Clientes..."
                  Set rstCancelamento = CreateObject("ADODB.RecordSet")
                  Set rstCancelamento.ActiveConnection = CnnConexao
                  rstCancelamento.Open SqlCancelamento, , adOpenKeyset, adCmdTable

        SCombo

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
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub mcroundbuttonReport_Click(Index As Integer)
        Select Case Index
               Case 0: SToExit
'               Case 1: SToStart
        End Select
End Sub
'
'Private Sub txtMotivo_Change()
'        mcroundbuttonReport(1).Enabled = True
'End Sub
'
'Private Sub txtMotivo_GotFocus()
'        With txtMotivo
'             .SelLength = .MaxLength
'             .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtMotivo_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then mcroundbuttonReport(1).SetFocus
'End Sub
'
'Private Sub txtMotivo_LostFocus()
'        txtMotivo.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtProduto_Change()
'        mcroundbuttonReport(1).Enabled = True
'End Sub
'
'Private Sub txtProduto_GotFocus()
'        With txtProduto
'             .SelLength = .MaxLength
'             .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtProduto_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FBloqueio("Produto") Then txtQuantidade.SetFocus
'        End If
'End Sub
'
'Private Sub txtProduto_LostFocus()
'        txtProduto.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtQuantidade_Change()
'        mcroundbuttonReport(1).Enabled = True
'End Sub
'
'Private Sub txtQuantidade_GotFocus()
'        With txtQuantidade
'             .SelLength = .MaxLength
'             .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtQuantidade_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FBloqueio("Quantidade") Then txtMotivo.SetFocus
'        End If
'End Sub
'
'Private Sub txtQuantidade_LostFocus()
'        txtQuantidade.BackColor = IniColorLostFocus
'End Sub

