VERSION 5.00
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form EventosRecibos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Emissão de Recibos"
   ClientHeight    =   6810
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12285
   Icon            =   "Eventos_Recibos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6810
   ScaleWidth      =   12285
   Begin VB.Frame FrameEstoque 
      BackColor       =   &H00E0E0E0&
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
      Height          =   6735
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12255
      Begin VB.CommandButton cmdSearch 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   0
         Left            =   11520
         TabIndex        =   19
         Top             =   960
         Width           =   375
      End
      Begin VB.CheckBox ChkReciboPagamento 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Recibo de Recebimento"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   615
         Left            =   2160
         TabIndex        =   18
         Top             =   4200
         Width           =   3135
      End
      Begin VB.TextBox txtCPF 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   2160
         MaxLength       =   90
         TabIndex        =   16
         Top             =   1440
         Width           =   3015
      End
      Begin VB.TextBox txtIDRecibo 
         BackColor       =   &H000000C0&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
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
         Left            =   6120
         MaxLength       =   20
         TabIndex        =   15
         Top             =   480
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox txtNome 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   2160
         MaxLength       =   90
         TabIndex        =   14
         Top             =   960
         Width           =   9375
      End
      Begin VB.TextBox TxtExtenso 
         Appearance      =   0  'Flat
         BackColor       =   &H0000FFFF&
         Height          =   315
         Index           =   0
         Left            =   2160
         MaxLength       =   255
         TabIndex        =   10
         Top             =   3600
         Width           =   9375
      End
      Begin VB.TextBox TxtValor 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   2160
         MaxLength       =   12
         TabIndex        =   8
         Top             =   1920
         Width           =   1695
      End
      Begin VB.TextBox TxtReferente 
         Appearance      =   0  'Flat
         Height          =   1035
         Left            =   2160
         MaxLength       =   255
         MultiLine       =   -1  'True
         TabIndex        =   6
         Top             =   2400
         Width           =   9375
      End
      Begin VB.TextBox txtAutomatico 
         BackColor       =   &H000000C0&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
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
         Left            =   4680
         MaxLength       =   20
         TabIndex        =   1
         Top             =   480
         Visible         =   0   'False
         Width           =   975
      End
      Begin rdActiveDate.ActiveDate actData 
         Height          =   315
         Left            =   2160
         TabIndex        =   2
         Top             =   480
         Width           =   1665
         _ExtentX        =   2937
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   1
         Left            =   5400
         TabIndex        =   11
         ToolTipText     =   "Relatórios"
         Top             =   4920
         Width           =   1830
         _ExtentX        =   3228
         _ExtentY        =   1508
         Caption         =   "Imprimir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_Recibos.frx":08CA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   0
         Left            =   3120
         TabIndex        =   12
         ToolTipText     =   "Incluir um novo Cliente."
         Top             =   4920
         Width           =   1830
         _ExtentX        =   3228
         _ExtentY        =   1508
         Caption         =   "Novo"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_Recibos.frx":0AC7
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   2
         Left            =   7680
         TabIndex        =   13
         ToolTipText     =   "Sair do cadastro de Fornecedores"
         Top             =   4920
         Width           =   1830
         _ExtentX        =   3228
         _ExtentY        =   1508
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
         Picture         =   "Eventos_Recibos.frx":0CAC
         BackColor       =   14215660
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "CNPJ/CPF:"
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
         Left            =   1080
         TabIndex        =   17
         Top             =   1440
         Width           =   1035
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Extenso:"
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
         Index           =   3
         Left            =   675
         TabIndex        =   9
         Top             =   3600
         Width           =   1440
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor:"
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
         Index           =   2
         Left            =   1530
         TabIndex        =   7
         Top             =   1920
         Width           =   585
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Nome:"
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
         Left            =   1485
         TabIndex        =   5
         Top             =   960
         Width           =   630
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Data:"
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
         Left            =   1560
         TabIndex        =   4
         Top             =   480
         Width           =   555
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Referente a:"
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
         Index           =   4
         Left            =   870
         TabIndex        =   3
         Top             =   2400
         Width           =   1245
      End
   End
End
Attribute VB_Name = "EventosRecibos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstRecibos As New ADODB.Recordset
Dim CountLine As Integer
Dim ExtensoOne As String
Dim ExtensoTwo As String

Private Sub SToReport()
        CnnConexao.Execute "Delete * from Eventos_Recibos"
         
         SToSave
        
        S_Message "Ativando Impressão de Recibos..."
       
        If Trim(txtIDRecibo.Text) <> vbNullString Then
           If rstRecibos.RecordCount > 0 Then rstRecibos.MoveFirst
           rstRecibos.Find "ID_Recibo = " & txtIDRecibo.Text
           If Not rstRecibos.EOF Then
                        Dim CountTable As Long
                        
                        Dim Formula As String
                        Dim CrystalStructure As String
                        Let CrystalStructure = "rtpRecibo.rpt"
                        Let Formula = "not {Eventos_Recibos.FlagExclusao} and {Eventos_Recibos.ID_Recibo} = " & txtIDRecibo.Text
                        S_Message "Verifica o path..."
                        If Dir(IniPathStructureReport & CrystalStructure) = vbNullString Then
                              S_ErroBox "Relatório não encontrado...", _
                                      "Não foi encontrado o relatório no path -> " & IniPathStructureReport, _
                                     "Falha no relatório..."
                           GoTo GoSToReport
                        End If
               
                        S_Message "Carregando View do Relatório..."
                                Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & CrystalStructure)
                                Set pCrystalDatabase = pCrystalReport.Database
                                Set pCrystalDatabaseTables = pCrystalDatabase.Tables
                                
                                
                       S_Message "Verificando localização da base de dados..."
                                For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                                    pCrystalDatabaseTable.Location = IniPathDataBase
                                Next
                                pCrystalReport.RecordSelectionFormula = Formula
                       
                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview
                
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        ToolsIimpression.SetFocus 'ZOrder = True
           Else
              S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça a condição informada.", "Busca sem sucesso..."
           End If
        End If
GoSToReport:
        S_EndOFMessage
End Sub


Private Sub SToSave()
          
          If Not FRecibo("Valor") Then Exit Sub
          If Not FRecibo("Cliente") Then Exit Sub
          If Not FRecibo("Data") Then Exit Sub
          If Not FRecibo("Referente") Then Exit Sub
          
          If MsgBox("Confirma Emissão do Recibo?", _
                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                       "Pedido de Gravação...") = vbNo Then GoTo GoSToSave

        
          
          S_Message "Gravando Recibo..."
                 With rstRecibos
'                      If txtIDRecibo.Text = vbNullString Then
                          .AddNew
 '                     End If
                      SValorDoBoleto txtValor.Text
                      !ID_Empresa = EmpresaID
                      !data = actData.Text
                      !Nome = IIf(IsNull(txtNome.Text), vbNullString, txtNome.Text)
                      !Valor = CDbl(txtValor.Text)
                      !CPF = IIf(IsNull(txtCPF), vbNullString, txtCPF)
                      !Referente = IIf(IsNull(TxtReferente.Text), vbNullString, TxtReferente.Text)
                      !ValorExtenso = ExtensoOne
                      !FlagRecebimento = IIf(ChkReciboPagamento.Value, 1, 0)
                      .Update
                      .Requery
                      txtIDRecibo.Text = !ID_Recibo
                End With

GoSToSave:
             S_EndOFMessage
End Sub

Private Sub SToNew()
        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        txtIDRecibo.Text = vbNullString
        actData.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
        actData.SetFocus
End Sub

Private Sub SToExit()
          Unload Me
End Sub


Private Sub actData_GotFocus()
        actData.SelLength = Len(actData.Text)
        actData.BackColor = IniColorGoFocus
End Sub

Private Sub actData_KeyPress(KeyAscii As Integer)
        On Error GoTo errGoToData
        If KeyAscii = vbKeyReturn Then txtNome.SetFocus
        Exit Sub
        
errGoToData:
        S_EndOFMessage
End Sub

Private Sub actData_LostFocus()
        actData.BackColor = IniColorLostFocus
End Sub



Private Sub cmdSearch_Click(Index As Integer)
         With ToolsSensitiveSearchCadastros
            .PassVarWhoForm = Me.Name
            .PassVarWhoField = "Clientes"
            .Show
        End With
End Sub

Private Sub txtCPF_GotFocus()
        With txtCPF
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCPF_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
             If FRecibo("CPF") Then txtValor.SetFocus
         End If
End Sub

Private Sub txtCPF_LostFocus()
        txtCPF.BackColor = IniColorLostFocus
End Sub

Private Sub txtNome_GotFocus()
        txtNome.SelLength = Len(txtNome.Text)
        txtNome.BackColor = IniColorGoFocus
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCPF.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
       'If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        On Error GoTo errRecibo
        Let VersaoWin = "V1.0.0.0 - "
        S_CenterFormsSon HBSLoc, Me, 800
        Me.Caption = VersaoWin
        S_BackColor Me
        Show
        Let SqlView = "Select * From  Eventos_Recibos " & _
                             "Where ((Eventos_Recibos.FlagExclusao)=False)"
        rstRecibos.Open SqlView, CnnConexao, adOpenKeyset, adCmdTable

        actData.Text = Date
        actData.SetFocus

errRecibo:
       S_EndOFMessage
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        Set rstRecibos = Nothing
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
   
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 0: SToNew
               Case 1: SToReport
               Case 2: SToExit
        End Select
End Sub


Private Sub txtNome_LostFocus()
      txtNome.BackColor = IniColorLostFocus
End Sub

Private Sub TxtReferente_GotFocus()
        With TxtReferente
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtReferente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
End Sub

Private Sub TxtReferente_LostFocus()
        TxtReferente.BackColor = IniColorLostFocus
End Sub

Private Sub txtValor_GotFocus()
        With txtValor
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                If FRecibo("Valor") Then
                    SValorDoBoleto txtValor.Text
                    TxtReferente.SetFocus
               End If
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
                 KeyAscii = 0
        End If
End Sub

Private Sub txtValor_LostFocus()
        txtValor.BackColor = IniColorLostFocus
        txtValor.Text = Format(txtValor, cMaskCurrency)
End Sub

Private Function FRecibo(aFields As String) As Boolean
        Dim Flag As Boolean
        Let Flag = True

        Select Case aFields
               Case "Data"
                    If actData.Text = vbNullString Then
                       S_ErroBox "Não foi informado a data do Recibo.", _
                                 "Informe a data em que o Recibo foi realizado.", _
                                 "Validação de Campos"
                       Flag = False
                    End If
               
               Case "Cliente"
                    With txtNome
                         If Trim(.Text) = vbNullString Then
                            S_ErroBox "Não foi informado nenhum Cliente", _
                                      "Informe um cliente para continuar o Recibo.", _
                                      "Validação de Campos."
                            Let Flag = False
                         End If
                    End With
                Case "Referente"
                     With TxtReferente
                         If Trim(.Text) = vbNullString Then
                            S_ErroBox "Não foi informado o campo Referente", _
                                      "Informe o conteudo do campo Referente para continuar o Recibo.", _
                                      "Validação de Campos."
                            Let Flag = False
                         End If
                    End With
                Case "Valor"
                    If txtValor.Text = vbNullString Then
                       S_ErroBox "Não foi informado o Valor do Recibo.", _
                                 "Informe a Valor que deseja utilizar.", _
                                 "Validação de Campos"
                       Flag = False
                    End If
               Case "CPF"
                       If Trim(txtCPF.Text) = vbNullString Then
                          S_ErroBox "O Campo CNPJ não pode ficar Vazio.", _
                                        "Este é um campo chave, ou seja, um campo de busca e diferenciação entre registro, por isso é importante o seu preenchimento.", _
                                        "Validação de Campo..."
                          Flag = False
                       End If
                       
                       'Validacao
                       If Len(F_OnlyNumbers(txtCPF.Text)) = 11 Then
                          If IniValidationCnpj Then
                             If Not Is_CPF(F_OnlyNumbers(txtCPF.Text)) Then
                                S_ErroBox "O CPF é invalido", _
                                          "Pela conferência dos números que compoem o CPF, não há validação dos digitos.  Verifique erros de digitação", _
                                          "Validação de Campos..."
                                Flag = False
                             End If
                          End If
                          If Len(txtCPF.Text) = 11 Then txtCPF.Text = Left$(txtCPF.Text, 3) + "." + Mid$(txtCPF.Text, 4, 3) + "." + Mid$(txtCPF.Text, 7, 3) + "-" + Right$(txtCPF.Text, 2)
                       Else
                          If IniValidationCnpj Then
                             If Not Is_CNPJ(F_OnlyNumbers(txtCPF.Text)) Then
                                     S_ErroBox "O CNPJ é invalido", _
                                               "Pela conferência dos números que compõem o CNPJ, não há validação dos digitos.  Verifique erros de digitação.", _
                                               "Validação de Campos"
                                     Flag = False
                             End If
                          End If
                          If Len(txtCPF.Text) = 14 Then txtCPF.Text = Left$(txtCPF.Text, 2) + "." + Mid$(txtCPF.Text, 3, 3) + "." + Mid$(txtCPF.Text, 6, 3) + "/" + Mid$(txtCPF.Text, 9, 4) + "-" + Right$(txtCPF.Text, 2)
                    End If
                    
        End Select

        If Not Flag Then
           Select Case aFields
                  Case "Data": actData.SetFocus
                  Case "Cliente": txtNome.SetFocus
                  Case "Valor": txtValor.SetFocus
                  Case "CPF": txtCPF.SetFocus
                  Case "Referente": TxtReferente.SetFocus
                  
           End Select
        End If
        FRecibo = Flag
End Function


Private Sub SValorDoBoleto(argValue As Currency)
        
        S_ToDivideInLine F_ValueExtensive(CDbl(argValue)), 150
        ExtensoOne = pExtensiveLineOne
        TxtExtenso(0).Text = ExtensoOne
End Sub

