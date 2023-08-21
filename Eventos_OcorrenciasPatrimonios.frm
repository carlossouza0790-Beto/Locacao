VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form EventosOcorrenciasPatrimonios 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Ocorrências de Patrimonios"
   ClientHeight    =   8640
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14145
   Icon            =   "Eventos_OcorrenciasPatrimonios.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8640
   ScaleWidth      =   14145
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   8535
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   13935
      Begin VB.TextBox txtIDEquipamento 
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
         TabIndex        =   17
         Top             =   1200
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtIDPatrimonio 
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
         TabIndex        =   15
         Top             =   840
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtIDOcorrencia 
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
         TabIndex        =   14
         Top             =   480
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtEquipamento 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   4440
         TabIndex        =   11
         Top             =   480
         Width           =   6255
      End
      Begin VB.TextBox txtPatrimonio 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1080
         MaxLength       =   10
         TabIndex        =   1
         ToolTipText     =   "Informe o Patrimonio"
         Top             =   480
         Width           =   2895
      End
      Begin VB.TextBox txtOcorrencia 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   780
         Left            =   1125
         MaxLength       =   225
         MultiLine       =   -1  'True
         TabIndex        =   3
         ToolTipText     =   "Informe a Descrição da Ocorrência"
         Top             =   1680
         Width           =   9735
      End
      Begin rdActiveDate.ActiveDate ActDataOcorrencia 
         Height          =   315
         Left            =   1080
         TabIndex        =   2
         ToolTipText     =   "Data da Ocorrência"
         Top             =   1080
         Width           =   2865
         _ExtentX        =   5054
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridOcorrencias 
         Height          =   5175
         Left            =   120
         TabIndex        =   7
         Top             =   3240
         Width           =   13695
         _ExtentX        =   24156
         _ExtentY        =   9128
         _Version        =   393216
         FixedCols       =   0
         BackColorBkg    =   -2147483643
         Appearance      =   0
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   1
         Left            =   11160
         TabIndex        =   8
         ToolTipText     =   "Exclusão da Ocorrência"
         Top             =   1920
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1085
         Caption         =   "Excluir Ocorrência"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_OcorrenciasPatrimonios.frx":3AFA
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   0
         Left            =   11160
         TabIndex        =   4
         ToolTipText     =   "Salvar Ocorrência"
         Top             =   1200
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1085
         Caption         =   "Salvar Ocorrência"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_OcorrenciasPatrimonios.frx":3CE1
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   2
         Left            =   11160
         TabIndex        =   13
         ToolTipText     =   "Relatórios"
         Top             =   480
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1085
         Caption         =   "Relatórios          "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_OcorrenciasPatrimonios.frx":3E6C
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin SimpleCombo.Combo CmbStatus 
         Height          =   315
         Left            =   4440
         TabIndex        =   16
         ToolTipText     =   "SubGrupo Financeiro"
         Top             =   1080
         Width           =   3255
         _ExtentX        =   5741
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
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Status:"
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
         Left            =   4485
         TabIndex        =   12
         Top             =   840
         Width           =   750
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Equipamento:"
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
         Left            =   4440
         TabIndex        =   10
         Top             =   240
         Width           =   1350
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ocorrência:"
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
         TabIndex        =   9
         Top             =   1440
         Width           =   1155
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ocorrido em:"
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
         Index           =   29
         Left            =   1080
         TabIndex        =   6
         Top             =   840
         Width           =   1275
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Patrimônio:"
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
         Left            =   1080
         TabIndex        =   5
         Top             =   240
         Width           =   1110
      End
   End
End
Attribute VB_Name = "EventosOcorrenciasPatrimonios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstOcorrencias As New ADODB.Recordset
Private Sub SCombos()
        Dim rstCombo As New ADODB.Recordset
        Dim cmdCombo As New ADODB.Command
        
        Set cmdCombo.ActiveConnection = CnnConexao
            cmdCombo.CommandText = "Pesquisa_StatusPatrimonio"
        Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
        With rstCombo
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                CmbStatus.DataArray = .GetRows(.RecordCount)
             End If
             .Close
             Set rstCombo = Nothing
             Set cmdCombo = Nothing
        End With
End Sub
Private Sub SOcorrencias(argID As Long)
        On Error GoTo ErroOcorrencia

        Dim rstOcorrencias As New ADODB.Recordset
        Dim cmdOcorrencias As New ADODB.Command
        
        Set cmdOcorrencias.ActiveConnection = CnnConexao
            cmdOcorrencias.CommandText = "SP_ReturnPatrimonioOcorrencias"
        Set rstOcorrencias = cmdOcorrencias.Execute(, txtPatrimonio.Text, adCmdStoredProc)
        With rstOcorrencias
              STitle
              Do While Not .EOF
                        
                       MSHFlexGridOcorrencias.TextMatrix(MSHFlexGridOcorrencias.Rows - 1, 0) = !ID_ProdutoOcorrencia
                       MSHFlexGridOcorrencias.TextMatrix(MSHFlexGridOcorrencias.Rows - 1, 1) = IIf(IsNull(!DataOcorrencia), vbNullString, !DataOcorrencia)
                       MSHFlexGridOcorrencias.TextMatrix(MSHFlexGridOcorrencias.Rows - 1, 2) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                       MSHFlexGridOcorrencias.TextMatrix(MSHFlexGridOcorrencias.Rows - 1, 3) = IIf(IsNull(!Ocorrencia), vbNullString, !Ocorrencia)
                       MSHFlexGridOcorrencias.TextMatrix(MSHFlexGridOcorrencias.Rows - 1, 4) = IIf(IsNull(!status), vbNullString, !status)
                       MSHFlexGridOcorrencias.TextMatrix(MSHFlexGridOcorrencias.Rows - 1, 5) = IIf(IsNull(!ID_Patrimonio), 0, !ID_Patrimonio)
                       MSHFlexGridOcorrencias.TextMatrix(MSHFlexGridOcorrencias.Rows - 1, 6) = IIf(IsNull(!ID_Status), 0, !ID_Status)
                       MSHFlexGridOcorrencias.AddItem vbNullString
                       .MoveNext
               Loop
               .Close
               Set rstOcorrencias = Nothing
               Set cmdOcorrencias = Nothing
         End With

ErroOcorrencia:
         S_EndOFMessage
End Sub
Private Function FVerificaPatrimonioExiste(argPatrimonio As String) As Boolean
On Error GoTo ErroVerificaPatrimonio
        If argPatrimonio = "" Then Exit Function

        Dim rstVerificaPatrimonioExiste As New ADODB.Recordset
        Dim cmdVerificaPatrimonioExiste As New ADODB.Command
        
        Set cmdVerificaPatrimonioExiste.ActiveConnection = CnnConexao
            cmdVerificaPatrimonioExiste.CommandText = "SPReturn_VerificaPatrimonioExiste"
        Set rstVerificaPatrimonioExiste = cmdVerificaPatrimonioExiste.Execute(, argPatrimonio, adCmdStoredProc)
        With rstVerificaPatrimonioExiste
             If .RecordCount = 0 Then
                        S_ErroBox "Este Codigo de Patrimônio " & argPatrimonio & " não está cadastrado.", "Patrimonio não existe.", "Validação de Dados"
                        FVerificaPatrimonioExiste = False
             Else
                  If !ID_Cliente > 0 Then
                        S_ErroBox "Esse patrimonio está locado.", "Patrimonio Locado.", "Validação de Dados"
                        txtPatrimonio.Text = ""
                  Else
                        txtIDPatrimonio.Text = !ID_Patrimonio
                        txtIdEquipamento = !ID_Produto
                        txtEquipamento.Text = !Descricao
                        FVerificaPatrimonioExiste = True
                        SOcorrencias txtIDPatrimonio.Text
                  End If
             End If
        End With
        
ErroVerificaPatrimonio:

End Function
Private Sub STitle()
        With MSHFlexGridOcorrencias
                    .Clear: .Rows = 2: .Cols = 7: .Row = 0
                    .Col = 0: .ColWidth(0) = 0
                    .Col = 1: .ColWidth(1) = 1500: .Text = "Data": .ColAlignmentFixed(1) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .Col = 2: .ColWidth(2) = 1500: .Text = "Patrimonio": .ColAlignmentFixed(2) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .Col = 3: .ColWidth(3) = 9150: .Text = "Ocorrência": .ColAlignmentFixed(3) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .Col = 4: .ColWidth(4) = 1500: .Text = "Status": .ColAlignmentFixed(4) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .Col = 5: .ColWidth(5) = 0
                    .Col = 6: .ColWidth(6) = 0
                    .BackColorFixed = &HC00000
        End With
            
End Sub
Private Sub SToNew()
 On Error GoTo errGoSToNew
         Dim Controles As Control
         For Each Controles In Me.Controls
             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
             If TypeOf Controles Is Combo Then Controles.id = 0
         Next
         CmbStatus.id = 0
         ActDataOcorrencia.Text = Date
errGoSToNew:

End Sub

Private Sub SToExclude()

        On Error GoTo errGoSToExcludeOcorrencia

        Dim Flag As Boolean

        If Trim(txtIDOcorrencia.Text) = vbNullString Then
           S_ErroBox "Sem Ocorrencia ativa na tela...", _
                     "Para poder excluir é necessário que o Ocorrencia esteja ativa em tela.", _
                     "Exclusão cancelada..."
           Exit Sub
        End If

        If MsgBox("Deseja realmente Excluir essa Ocorrência ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then GoTo errGoSToExcludeOcorrencia
        
        CnnConexao.Execute "Delete * from Vendas_CadastroProdutosOcorrencias " & _
                           "Where ID_ProdutoOcorrencia = " & txtIDOcorrencia.Text
                           
        MsgBox "Registro Excluido com Sucesso!", vbExclamation + vbOKOnly, "Exclusão de Ocorrencia"
        SOcorrencias txtPatrimonio.Text
        SToNew
        
errGoSToExcludeOcorrencia:
        S_EndOFMessage

End Sub
Private Sub StoSaveOcorrencia()
        
        S_Message "Consistindo dos dados para gravação..."
                        If Not FOcorrencias("IDPatrimonio") Then Exit Sub
                        If Not FOcorrencias("DataOcorrencia") Then Exit Sub
                        If Not FOcorrencias("Ocorrencia") Then Exit Sub
                        If Not FOcorrencias("Patrimonio") Then Exit Sub
                        If Not FOcorrencias("Status") Then Exit Sub
                        
        S_Message "Gravando..."
                     With rstOcorrencias
                        If Trim(txtIDOcorrencia.Text) = vbNullString Then
                           .AddNew
                        Else
                           If .RecordCount > 0 Then .MoveFirst
                           .Find "ID_ProdutoOcorrencia =" & txtIDOcorrencia.Text
                           If Not .EOF Then
                              If MsgBox("Esta Ocorrencia ja existe. Deseja altera-la ?", _
                                            vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                                            "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                            Else
                               .AddNew
                            End If
                        End If
                        
                        !ID_Patrimonio = IIf(Trim(txtIDPatrimonio.Text) = vbNullString, Null, txtIDPatrimonio.Text)
                        !PATRIMONIO = IIf(Trim(txtPatrimonio.Text) = vbNullString, Null, txtPatrimonio.Text)
                        !Equipamento = IIf(Trim(txtEquipamento.Text) = vbNullString, Null, txtEquipamento.Text)
                        !ID_Status = CmbStatus.id
                        !DataOcorrencia = ActDataOcorrencia.Text
                        !Ocorrencia = txtOcorrencia.Text
                        !DataCadastro = Date
                        .Update
                        .Requery
                        CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set FlagManutencao = " & IIf(CmbStatus.Column(2), 1, 0) & _
                                             " where ID_Patrimonio = " & txtIDPatrimonio.Text
                   End With
                  
                   SOcorrencias txtIDPatrimonio.Text
                   SToNew
GoSToSave:
          S_EndOFMessage
End Sub

Private Function FOcorrencias(aField As String) As Boolean
        Dim Flag As Boolean
        Let Flag = True
        Select Case aField
               Case "IDPatrimonio"
                    If Trim(txtIDPatrimonio.Text) = vbNullString Then
                           S_ErroBox "Patrimonio não pode ficar em branco...", _
                                     "Informe o codigo do Patrimonio.", _
                                     "Validação de Campos."
                           Flag = False
                    End If
               Case "Patrimonio"
                        If Trim(txtPatrimonio.Text) = vbNullString Then
                           S_ErroBox "Patrimonio não pode ficar em branco...", _
                                     "Informe o codigo do Patrimonio.", _
                                     "Validação de Campos."
                           Flag = False
                        End If
               Case "Data"
                    If Trim(ActDataOcorrencia.Text) = vbNullString Then
                        S_ErroBox "Data da Ocorrência em Branco...", _
                                  "O campo Data da Ocorrência não pode ficar vazio...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
               Case "Status"
                    If CmbStatus.id = 0 Then
                       S_ErroBox "Status da Ocorrência não informada...", _
                                 "Informe o Status da Ocorrência ...", _
                                 "Validação de Campos."
                        Flag = False
                    End If
              
               Case "Ocorrencia"
                    If Trim(txtOcorrencia.Text) = vbNullString Then
                        S_ErroBox "Ocorrencia em Branco...", _
                                  "O campo Ocorrencia não pode ficar vazio...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case aField
                    Case "Patrimonio": txtPatrimonio.SetFocus
                    Case "Data": ActDataOcorrencia.SetFocus
                    Case "Status": CmbStatus.SetFocus
                    Case "Ocorrencia": txtOcorrencia.SetFocus
            End Select
        End If

        FOcorrencias = Flag
End Function

Private Sub ActDataOcorrencia_GotFocus()
        With ActDataOcorrencia
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActDataOcorrencia_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then CmbStatus.SetFocus
End Sub

Private Sub CboPatrimonioOcorrencia_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtOcorrencia.SetFocus
End Sub

Private Sub CmbStatus_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtOcorrencia.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_CenterFormsSon HBSLoc, Me, 800
        Show
        Me.Top = 60
        S_BackColor Me

        Let SqlView = "Select * From Vendas_CadastroProdutosOcorrencias "
        Set rstOcorrencias = CreateObject("ADODB.RecordSet")
        Set rstOcorrencias.ActiveConnection = CnnConexao
            rstOcorrencias.Open SqlView, , adOpenKeyset, adCmdTable
        SCombos
        STitle
        SToNew
        txtPatrimonio.SetFocus
       
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstOcorrencias.Close
        Set rstOcorrencias = Nothing
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
               Case 0: StoSaveOcorrencia
               Case 1: SToExclude
               Case 2: SToReport
        
        End Select
End Sub
Private Sub SToReport()
        With EventosRelatorios
             '.pToReportOption(0, 0) = "Ocorrências"
            '.PassVarWhoSql = "Pesquisa_Patrimonio"
            .Show
        End With
        ReDim pToReportOption(0 To 2, 0 To 2)
         
        pToReportOption(0, 0) = "Ocorrências": pToReportOption(0, 1) = 1
        S_ReportsFinanceiros "rptOcorrencias.rpt", "Vendas_CadastroProdutosOcorrencias", cOpcaoInDireta, 0
         
        
End Sub
Private Sub MSHFlexGridOcorrencias_Click()
         S_ToMarkActiveCell MSHFlexGridOcorrencias.Col, MSHFlexGridOcorrencias.Row, MSHFlexGridOcorrencias
End Sub

Private Sub MSHFlexGridOcorrencias_DblClick()
On Error Resume Next
        txtIDOcorrencia.Text = MSHFlexGridOcorrencias.TextMatrix(MSHFlexGridOcorrencias.Row, 0)
        ActDataOcorrencia.Text = MSHFlexGridOcorrencias.TextMatrix(MSHFlexGridOcorrencias.Row, 1)
        txtPatrimonio.Text = MSHFlexGridOcorrencias.TextMatrix(MSHFlexGridOcorrencias.Row, 2)
        txtOcorrencia.Text = MSHFlexGridOcorrencias.TextMatrix(MSHFlexGridOcorrencias.Row, 3)
        CmbStatus.id = MSHFlexGridOcorrencias.TextMatrix(MSHFlexGridOcorrencias.Row, 6)
End Sub

Private Sub txtOcorrencia_GotFocus()
        With txtOcorrencia
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtOcorrencia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then StoSaveOcorrencia
End Sub

Private Sub txtOcorrencia_LostFocus()
         txtOcorrencia.BackColor = IniColorLostFocus
End Sub

Private Sub txtPatrimonio_GotFocus()
        With txtPatrimonio
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPatrimonio_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               If FVerificaPatrimonioExiste(txtPatrimonio.Text) Then
                   ActDataOcorrencia.SetFocus
               Else
                   txtPatrimonio.Text = vbNullString
                   txtPatrimonio.SetFocus
               End If
        End If
End Sub

Private Sub txtPatrimonio_LostFocus()
        txtPatrimonio.BackColor = IniColorLostFocus
        FVerificaPatrimonioExiste (txtPatrimonio.Text)
End Sub
