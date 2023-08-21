VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Begin VB.Form FinanceiroFinanceiroParcelas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Pagamentos parcelas."
   ClientHeight    =   3195
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10065
   Icon            =   "Financeiro_FinanceiroParcelas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   10065
   Begin VB.Frame FrameContasParceladas 
      Height          =   3015
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   9855
      Begin rdActiveDate.ActiveDate ActiveDateParcelamento 
         Height          =   315
         Left            =   2640
         TabIndex        =   11
         Top             =   1560
         Visible         =   0   'False
         Width           =   1305
         _ExtentX        =   2302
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
      Begin VB.CommandButton CommandParcelamento 
         Caption         =   " &Recibo"
         Height          =   375
         Index           =   3
         Left            =   8280
         MaskColor       =   &H00404040&
         TabIndex        =   10
         Top             =   1680
         Width           =   1455
      End
      Begin VB.Timer TimerParcelamento 
         Left            =   8280
         Top             =   2280
      End
      Begin SimpleCombo.Combo ComboFormaDePagamento 
         Height          =   315
         Left            =   1200
         TabIndex        =   9
         Top             =   1320
         Visible         =   0   'False
         Width           =   855
         _ExtentX        =   1508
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
      Begin VB.TextBox txtTotalPago 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   6600
         TabIndex        =   8
         Text            =   "0,00"
         Top             =   2560
         Width           =   1575
      End
      Begin VB.CommandButton CommandParcelamento 
         Caption         =   "<< &Voltar"
         Height          =   375
         Index           =   2
         Left            =   8280
         MaskColor       =   &H00404040&
         TabIndex        =   7
         Top             =   1200
         Width           =   1455
      End
      Begin VB.CommandButton CommandParcelamento 
         Caption         =   "&Excluir"
         Height          =   375
         Index           =   1
         Left            =   8280
         MaskColor       =   &H00404040&
         TabIndex        =   6
         Top             =   720
         Width           =   1455
      End
      Begin VB.CommandButton CommandParcelamento 
         Caption         =   "&Gravar"
         Height          =   375
         Index           =   0
         Left            =   8280
         MaskColor       =   &H00404040&
         TabIndex        =   5
         Top             =   240
         Width           =   1455
      End
      Begin VB.TextBox txtValorTotal 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   3600
         TabIndex        =   3
         Text            =   "0,00"
         Top             =   2560
         Width           =   1575
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridParcelamento 
         Height          =   2295
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   8055
         _ExtentX        =   14208
         _ExtentY        =   4048
         _Version        =   393216
         FixedCols       =   0
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Label LabelContasParceladas 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Total:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   1
         Left            =   2400
         TabIndex        =   4
         Top             =   2640
         Width           =   1170
      End
      Begin VB.Label LabelContasParceladas 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Pago:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   0
         Left            =   5400
         TabIndex        =   2
         Top             =   2640
         Width           =   1155
      End
   End
End
Attribute VB_Name = "FinanceiroFinanceiroParcelas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstParcelamento As New ADODB.Recordset
Dim SqlViewParcelamento As String

Dim lColorYesNot As Boolean

Private myID As Variant
Private myValor As Variant
Private myContaID As Variant

Public Property Get PassVarID() As Variant
        PassVarID = myID
End Property

Public Property Let PassVarID(ByVal vNovoValor As Variant)
         myID = vNovoValor
End Property
         
Public Property Get PassVarValor() As Variant
         PassVarValor = myValor
End Property

Public Property Let PassVarValor(ByVal vNovoValor As Variant)
         myValor = vNovoValor
End Property
         
Public Property Get PassContaID() As Variant
         PassContaID = myValor
End Property

Public Property Let PassContaID(ByVal vNovoValor As Variant)
         myContaID = vNovoValor
End Property

Private Sub SToRecibo()
           If Dir(IniPathStructureReport & "\Recibo_LancamentosParciais.rpt") = vbNullString Then
               S_ErroBox "Estrutura não localizada...", _
                             "A Estrutura do relatório não foi localizado no caminho <<" & IniPathStructureReport & ">>", _
                             "Validação de caminho..."
               Exit Sub
            End If
            
            S_Message "Carregando View do Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "\Recibo_LancamentosParciais.rpt")
                    Set pCrystalDatabase = pCrystalReport.Database
                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
    
            S_Message "Parametros redefinidos pelo sistema..."
                    S_ImpPreview
            
            S_ToDivideInLine F_ValueExtensive(CDbl(txtTotalPago.Text)), 58
            With pCrystalReport
                   .FormulaFields.GetItemByName("Valor").Text = "'" & Format(txtValorTotal.Text, cMaskCurrency) & "'"
                   .FormulaFields.GetItemByName("Quem").Text = "'Documento: " & FinanceiroFinanceiro.comEstabelecimento.Text & "'"
                   .FormulaFields.GetItemByName("ValorExtenso_I").Text = "'" & UCase(pExtensiveLineOne) & "'"
                   .FormulaFields.GetItemByName("ValorExtenso_II").Text = "'" & UCase(pExtensiveLineTwo) & "'"
                   .FormulaFields.GetItemByName("ObjetoDoRecibo_I").Text = "'Documento: " & FinanceiroFinanceiro.txtDocumento.Text & "'"
                   .FormulaFields.GetItemByName("ObjetoDoRecibo_II").Text = "'Deixa-se ciente que este recibo quitou apenas uma parte do valor intregal.'"
                   .FormulaFields.GetItemByName("ObjetoDoRecibo_III").Text = "'Do valor total de R$ " & FinanceiroFinanceiro.txtValor.Text & ", esta sendo quitada apenas R$ " & Format(txtValorTotal.Text, cMaskCurrency) & "'"
                   .FormulaFields.GetItemByName("DataExtensa").Text = "'" & F_DateExtense(Date) & "'"
                   .FormulaFields.GetItemByName("Assinatura").Text = "'Empresa'"
            End With
            ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
            ToolsIimpression.CRViewerRelatorios.ViewReport
            
            S_EndOFMessage
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SLoadForGrade()
On Error GoTo ErroLoadForGrade
          Dim rstConsultaParcelamento As New ADODB.Recordset
          Dim cmdConsultaParcelamento As New ADODB.Command
          
          Set cmdConsultaParcelamento.ActiveConnection = CnnConexao
              cmdConsultaParcelamento.CommandText = "[SP_ListarOsLancamentosParciais]"
          Set rstConsultaParcelamento = cmdConsultaParcelamento.Execute(, myID, adCmdStoredProc)
          With rstConsultaParcelamento
                 If .RecordCount > 0 Then .MoveLast: .MoveFirst
                 While Not .EOF
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 0) = !ID_Parcelamento
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 1) = !ID_FormaDePagamento
                         ComboFormaDePagamento.id = !ID_FormaDePagamento
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 2) = ComboFormaDePagamento.Text
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 3) = IIf(IsNull(!NroCheque), vbNullString, !NroCheque)
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 4) = IIf(IsNull(!ValorPago), vbNullString, Format(!ValorPago, cMaskCurrency))
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 5) = IIf(IsNull(!data), vbNullString, !data)
                         MSHFlexGridParcelamento.TextMatrix(MSHFlexGridParcelamento.Rows - 1, 6) = IIf(IsNull(!Observacao), vbNullString, !Observacao)
                         txtTotalPago.Text = Format(!ValorPago, cMaskCurrency)
                         MSHFlexGridParcelamento.AddItem vbNullString
                         
                         .MoveNext
                 Wend
                 .Close
                 Set rstConsultaParcelamento = Nothing
          End With
          
          SCalculoTotalNaGrade
          SLastLine MSHFlexGridParcelamento
          S_FlexColor RGB(223, 220, 220), RGB(255, 255, 255), MSHFlexGridParcelamento
ErroLoadForGrade:
End Sub

Private Sub SToSave()
       
          On Error GoTo errGoSToSave
        
          Dim CountDetalhes As Integer
          
          If MsgBox("Confirme o seu pedido de Gravação e/ou Alteração", _
                        vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                        "Gravação e/ou Alteração") = vbNo Then GoTo GoSToSave
                        
          'Excluir os atuais na banco de dados
          S_Message "Marcando para exclusao todos os itens"
                        CnnConexao.Execute "Delete * from Financeiro_FinancasParcelamento " & _
                                           "Where ID_Financas=" & myID
                                        
          S_Message "Gravando os detalhes do orçamento"
                            With rstParcelamento
                                   Dim SomaDoTotalDePagamento As Currency
                                   For CountDetalhes = 1 To MSHFlexGridParcelamento.Rows - 1
                                        If Trim(MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 4)) <> vbNullString Then
                                           .AddNew
                                           !ID_Financas = myID
                                           !ID_FormaDePagamento = MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 1)
                                           !ValorPago = CDbl(MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 4))
                                           !ValorTotal = CDbl(myValor)
                                           !NroCheque = IIf(MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 3) = vbNullString, Null, MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 3))
                                           !data = MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 5)
                                           !Observacao = IIf(UCase(MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 6)) = vbNullString, Null, UCase(MSHFlexGridParcelamento.TextMatrix(CountDetalhes, 6)))
                                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                                           SomaDoTotalDePagamento = SomaDoTotalDePagamento + !ValorPago
                                           .Update
                                        End If
                                   Next
                                   If pFlagParcelamento Then FinanceiroFinanceiro.txtRefazerParcelamento.Text = myID
                             End With
                             
           S_Message "Verificar se os pagamentos/recebimentos parciais atingiram o total do título."
                           Dim ValorDoTitulo As Currency
                           Dim ValorParcial As Currency

                           'Documento no financeiro
                           Dim rstFinanceiro As New ADODB.Recordset
                           Dim rstLancamentosParciais As New ADODB.Recordset
                           Dim cmdLancamentosParciais As New ADODB.Command
                           
                           'Abrindo o financeiro para procurar o valor total do titulo
                           rstFinanceiro.Open "Select * From Financeiro_Financas Where (((Financeiro_Financas.FlagExclusao)=False) and ((Financeiro_Financas.ID_Financas)=" & myID & "))", _
                                                     CnnConexao, adOpenKeyset, adCmdTable
                           With rstFinanceiro
                                  If .RecordCount > 0 Then Let ValorDoTitulo = IIf(IsNull(!Valor), 0, !Valor)
                           End With

                           'Abrindo os parciais e somando para comparar
                           Set cmdLancamentosParciais.ActiveConnection = CnnConexao
                           cmdLancamentosParciais.CommandText = "SP_SomaDosLancamentosParciais"
                           Set rstLancamentosParciais = cmdLancamentosParciais.Execute(, Array(myID), adCmdStoredProc)
                           With rstLancamentosParciais
                                  If .RecordCount > 0 Then Let ValorParcial = IIf(IsNull(!Total), 0, !Total)
                           End With
                           
                           'Comparar valores entre financeiro e parciais
                           If ValorParcial = ValorDoTitulo Then
                                    CnnConexao.Execute "Update Financeiro_Financas " & _
                                                       "Set ValorPago= " & CDbl(ValorParcial) & _
                                                       ", DataPagamento = '" & Format(Date, cMaskDateFour) & "'" & _
                                                       ", ID_Conta = " & myContaID & _
                                                       ", FlagStatus = true " & _
                                                       " Where ID_Financas = " & myID
                                     
                           Else
                                     CnnConexao.Execute "Update Financeiro_Financas " & _
                                                       "Set ValorParcial= " & CDbl(ValorParcial) & _
                                                       " Where ID_Financas = " & myID
                           End If
                           
                           'rstFinanceiro.Close
                           'Set rstFinanceiro = Nothing
                           rstLancamentosParciais.Close
                           Set rstLancamentosParciais = Nothing
                           Set cmdLancamentosParciais = Nothing
                           FinanceiroFinanceiro.txtParcial.Text = Format(txtTotalPago.Text, cMaskCurrency)
                           FinanceiroFinanceiro.txtAutomaticoParcial.Text = myID
           SToExit
           
GoSToSave:
          S_EndOFMessage
          Exit Sub
          
errGoSToSave:
        
         S_EndOFMessage
End Sub

Private Sub SToExclude()
          With MSHFlexGridParcelamento
                 If .TextMatrix(.Row, 4) = vbNullString Then
                    S_ErroBox "A linha que deseja excluir esta vazia.", _
                                  "Escolha uma linha que contenha valor.  Selecione esta linha e pressione Excluir.", _
                                  "Validação de Operação."
                 Else
                     .RemoveItem .Row
                     .AddItem vbNullString
                     .Row = .Rows - 1: .Col = 2
                 End If
          End With
          
          ActiveDateParcelamento.Visible = False
          ComboFormaDePagamento.Visible = False
          
          SCalculoTotalNaGrade
          SLastLine MSHFlexGridParcelamento
          S_FlexColor RGB(223, 220, 220), RGB(255, 255, 255), MSHFlexGridParcelamento
End Sub

Private Function FParcelamento(argString As String) As Boolean
          Dim Flag As Boolean
          
          Let Flag = True
          
          Select Case argString
                   Case "Data"
                           If Trim(ActiveDateParcelamento.Text) = vbNullString Then
                               S_ErroBox "Data ficou branca (Vazia).", _
                                             "Informe uma data válida.", _
                                             "Validação de Campos"
                               Let Flag = False
                           End If
          End Select
          
          If Not Flag Then
            Select Case argString
                     Case "Data"
                             ActiveDateParcelamento.Visible = True
                             ActiveDateParcelamento.SetFocus
            End Select
          End If
          
          FParcelamento = Flag
End Function

Private Sub SLastLine(aGrade As MSHFlexGrid)
        On Error GoTo errSLastLine
        Dim CountLine As Integer
        
        Let CountLine = 0
        aGrade.SetFocus
        For CountLine = 1 To aGrade.Rows - 1
          '  SendKeys "{DOWN}", True
        Next
        
errSLastLine:
           S_EndOFMessage
End Sub

Private Sub SCalculoTotalNaGrade()
          Dim pContadorLoop As Currency
          Dim xQuantidade As Integer
          Dim xValor As Currency

          txtTotalPago.Text = "0,00"
          With MSHFlexGridParcelamento
                 For pContadorLoop = 1 To .Rows - 1
                      If .TextMatrix(pContadorLoop, 4) = vbNullString Then Exit For
                      txtTotalPago.Text = Format(CDbl(txtTotalPago.Text) + CDbl(.TextMatrix(pContadorLoop, 4)), cMaskCurrency)
                 Next
           End With
           
           If CDbl(txtTotalPago.Text) = CDbl(txtValorTotal.Text) Then
              S_ErroBox "O Total Pago é igual ao Valor total", _
                        "Este documento esta quitado", _
                        "Validação de Valores"
              'TimerParcelamento.Interval = IIf(IniToShowItBlinks, 500, 0)
              CommandParcelamento(0).Enabled = True
              CommandParcelamento(0).SetFocus
           ElseIf CDbl(txtTotalPago.Text) > CDbl(txtValorTotal.Text) Then
                   S_ErroBox "O Valor informado é superior ao Valor Total do documento.", _
                                 "Informe um valor menor.", _
                                 "Validação de Valores"
                   CommandParcelamento(0).Enabled = False
           Else
              CommandParcelamento(0).Enabled = True
              TimerParcelamento.Interval = 0
           End If
           
           S_EndOFMessage
End Sub

Private Sub SCombos()
           Dim rstFormaDePagamento As New ADODB.Recordset
           
           Set rstFormaDePagamento = CreateObject("ADODB.Recordset")
           Set rstFormaDePagamento.ActiveConnection = CnnConexao
           rstFormaDePagamento.Open "SP_FormaDePagamento", , adOpenForwardOnly, adLockReadOnly, adCmdStoredProc
           STituloGrade
           With rstFormaDePagamento
                  ComboFormaDePagamento.DataArray = .GetRows(.RecordCount)
                  .Close
           End With
           Set rstFormaDePagamento = Nothing
End Sub

Private Sub STituloGrade()
          With MSHFlexGridParcelamento
                 .Clear
                 .Rows = 2: .Cols = 7
                 
                 .Row = 0: .Col = 0: .Text = vbNullString: .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                               .Col = 1: .Text = vbNullString: .ColWidth(1) = 0: .ColAlignment(1) = flexAlignCenterCenter
                               .Col = 2: .Text = "Condição": .ColWidth(2) = 1500: .ColAlignment(2) = flexAlignLeftCenter: .CellFontBold = True
                               .Col = 3: .Text = "Nº Cheque": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignRightCenter: .CellFontBold = True
                               .Col = 4: .Text = "Valor": .ColWidth(4) = 1000: .ColAlignment(4) = flexAlignRightCenter: .CellFontBold = True
                               .Col = 5: .Text = "Data": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignCenterCenter: .CellFontBold = True
                               .Col = 6: .Text = "Observação": .ColWidth(6) = 2460: .ColAlignment(6) = flexAlignLeftCenter: .CellFontBold = True
                 .Row = 1
          End With
End Sub

Private Sub SOpenTable(argForm As String, argView As String, argFlag As Boolean)
          On Error GoTo errSOpenTable
          
          If argFlag Then rstParcelamento.Close
          Set rstParcelamento = CreateObject("ADODB.RecordSet")
          Set rstParcelamento.ActiveConnection = CnnConexao
          rstParcelamento.Open SqlViewParcelamento, CnnConexao, adOpenKeyset, adCmdTable
          Exit Sub
          
errSOpenTable:
        Select Case F_Err(Err.Number, "SOpenTable", Me.Caption)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit:  Exit Sub
                 Case cErrEnd: End
        End Select
End Sub

Private Sub ComboCondicoesDePagamento_GotFocus()
          If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub ActiveDateParcelamento_GotFocus()
          ActiveDateParcelamento.SelLength = Len(ActiveDateParcelamento.Text)
          ActiveDateParcelamento.BackColor = IniColorGoFocus
End Sub

Private Sub ActiveDateParcelamento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
            If FParcelamento("Data") Then
               With MSHFlexGridParcelamento
                      .TextMatrix(.Row, 5) = Format(ActiveDateParcelamento.Text, cMaskDateFour)
                      ActiveDateParcelamento.Visible = False
                      .Col = 6: .SetFocus
               End With
            End If
         End If
End Sub

Private Sub ActiveDateParcelamento_LostFocus()
         ActiveDateParcelamento.BackColor = IniColorLostFocus
End Sub

Private Sub ComboFormaDePagamento_GotFocus()
         ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub ComboFormaDePagamento_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             With MSHFlexGridParcelamento
                    .TextMatrix(.Rows - 1, 1) = ComboFormaDePagamento.id
                    .TextMatrix(.Rows - 1, 2) = ComboFormaDePagamento.Text
                    ComboFormaDePagamento.Visible = False
                    .Col = 3: .SetFocus
             End With
          End If
End Sub

Private Sub CommandParcelamento_Click(Index As Integer)
          Select Case Index
                   Case 0: SToSave
                   Case 1: SToExclude
                   Case 2: SToExit
                   Case 3: SToRecibo
          End Select
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        
        On Error GoTo errGoForm_Load
        
        S_Message "Iniciando Janela de Clientes..."
                        S_CenterFormsSon HBSLoc, Me, 800
                        Me.Caption = IIf(pFinanceiroOperation, "Recebimentos", "Pagamentos") & " Parciais."
                        Show
        
        S_Message "Verificando existencia da tabela"
                        If Not F_ResearchTables("Financeiro_FinancasParcelamento") Then GoTo GoForm_Load
        
        S_Message "Estabelecendo conexão com o servidor de dados..."
                        Let SqlViewParcelamento = "Select * From Financeiro_FinancasParcelamento " & _
                                                  "Where ((Financeiro_FinancasParcelamento.FlagExclusao)=False)"
                               
        S_Message "Abrindo tabela Clientes..."
                        SOpenTable "Financeiro_FinancasParcelamento", SqlViewParcelamento, False
           
        S_Message "Carregando condições de pagamento."
                        SCombos
                        txtValorTotal.Text = Format(myValor, cMaskCurrency)
        S_Message "Título da grade..."
                        STituloGrade
                        SLoadForGrade
                        
        
        With MSHFlexGridParcelamento
               .TextMatrix(1, 0) = myID
               .Row = 1: .Col = 2: .SetFocus
                
               'Posicionando combo
               ComboFormaDePagamento.Visible = True
               ComboFormaDePagamento.Top = .Top + (.CellTop - 10)
               ComboFormaDePagamento.Left = .Left + (.CellLeft - 30)
               ComboFormaDePagamento.Height = (.CellHeight + 10)
               ComboFormaDePagamento.Width = .CellWidth
               ComboFormaDePagamento.SetFocus
        End With
        
        S_EndOFMessage
        Exit Sub
        
GoForm_Load:
           S_ErroBox "A Tabela de Financeiro Parcelado não foi localizado no banco de dados atual.", _
                         "Solicite o auxilio do seu suporte e/ou restaure o backup.", _
                         "Validação de banco de dados."
                         Exit Sub

errGoForm_Load:
        S_EndOFMessage
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
          On Error Resume Next
          
          Let pFlagParcelamento = False
          rstParcelamento.Close
          Set rstParcelamento = Nothing
          
          FinanceiroFinanceiro.Enabled = True
          'FinanceiroContas.Enabled = True
End Sub



Private Sub MSHFlexGridParcelamento_KeyPress(KeyAscii As Integer)
            On Error GoTo errMshfDetalhesKeyPress

            With MSHFlexGridParcelamento
                   Select Case KeyAscii
                            Case vbKeyReturn
                                   Select Case .Col
                                             Case 3
                                                     If Len(.Text) > 6 Then
                                                        S_ErroBox "Tamanho ultrapassado", _
                                                                      "Informe no número do cheque com até 6 posições.", _
                                                                      "Validação na Grade..."
                                                        .Col = 3: .SetFocus
                                                     Else
                                                        .Col = 4: .SetFocus
                                                     End If
                                             Case 4 'Valor
                                                     If Trim(.Text) = vbNullString Then
                                                        CommandParcelamento(0).SetFocus
                                                     Else
                                                         If CDbl(.Text) > CDbl(txtValorTotal.Text) Then
                                                            S_ErroBox "O Valor informado é superior ao Valor Total do documento.", _
                                                                          "Informe um valor menor ou igual ao do documento.", _
                                                                          "Validação de Valores"
                                                            .Col = 4: .SetFocus
                                                         Else
                                                            .Text = Format(.Text, cMaskCurrency)
                                                            .Col = 5
                                                            
                                                            ActiveDateParcelamento.Visible = True
                                                            ActiveDateParcelamento.Top = .Top + (.CellTop - 10)
                                                            ActiveDateParcelamento.Left = .Left + (.CellLeft - 30)
                                                            ActiveDateParcelamento.Height = (.CellHeight + 10)
                                                            ActiveDateParcelamento.Width = .CellWidth
                                                            ActiveDateParcelamento.SetFocus
                                                         End If
                                                     End If
                                            Case 5 'Data
                                                   If Trim(.Text) = vbNullString Then
                                                         S_ErroBox "A Data ficou branca (Vazia).", _
                                                                       "Informe uma Data válida.", _
                                                                       "Validação de Campos."
                                                         ActiveDateParcelamento.Visible = True
                                                         ActiveDateParcelamento.SetFocus
                                                   Else
                                                        .Col = 6
                                                   End If
                                            Case 6 'Observacao
                                                    .AddItem vbNullString
                                                    
                                                    SCalculoTotalNaGrade
                                                    SLastLine MSHFlexGridParcelamento
                                                    S_FlexColor RGB(223, 220, 220), RGB(255, 255, 255), MSHFlexGridParcelamento
                                                    
                                                    ActiveDateParcelamento.Visible = False
                                                    CommandParcelamento(0).Enabled = True
                                                    
                                                    .Row = .Rows - 1
                                                    .Col = 2

                                                    ComboFormaDePagamento.Visible = True
                                                    ComboFormaDePagamento.Top = .Top + (.CellTop - 10)
                                                    ComboFormaDePagamento.Left = .Left + (.CellLeft - 30)
                                                    ComboFormaDePagamento.Height = (.CellHeight + 10)
                                                    ComboFormaDePagamento.Width = .CellWidth
                                                    ComboFormaDePagamento.SetFocus
                                   End Select
                           Case vbKeyBack
                                   If .Col >= 2 And .Col <= 5 Then
                                      If Trim(.Text) <> vbNullString Then
                                         .Text = Left(.Text, Len(.Text) - 1)
                                        End If
                                   End If
                           Case 44
                                  If .Col = 4 Then .Text = .Text + Chr(KeyAscii)
                           Case Else
                                  If .Col >= 2 And .Col <= 5 Then
                                     If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                                  Else
                                     .Text = .Text + Chr(KeyAscii)
                                  End If
                 End Select
            End With

            Exit Sub

errMshfDetalhesKeyPress:
            S_ErroBox "Erro de digitação.", _
                          "Houve algum erro em alguma celula.  Verifique.", _
                          "Validação de Digitação."
            Exit Sub
End Sub

Private Sub MSHFlexGridParcelamento_SelChange()
          With MSHFlexGridParcelamento
                 Select Case .Col
                          Case 2
                                 ComboFormaDePagamento.id = IIf(.TextMatrix(.Row, 1) = vbNullString, 0, .TextMatrix(.Row, 1))
                                 ComboFormaDePagamento.Visible = True
                                 ComboFormaDePagamento.Top = .Top + (.CellTop - 10)
                                 ComboFormaDePagamento.Left = .Left + (.CellLeft - 30)
                                 ComboFormaDePagamento.Height = (.CellHeight + 10)
                                 ComboFormaDePagamento.Width = .CellWidth
                                 ComboFormaDePagamento.SetFocus
                          Case 4
                                 CommandParcelamento(0).Enabled = Not Trim(.TextMatrix(.Row, 4)) = vbNullString
                          Case 5
                                 ActiveDateParcelamento.Text = IIf(.TextMatrix(.Row, 5) = vbNullString, vbNullString, .TextMatrix(.Row, 5))
                                 ActiveDateParcelamento.Visible = True
                                 ActiveDateParcelamento.Top = .Top + (.CellTop - 10)
                                 ActiveDateParcelamento.Left = .Left + (.CellLeft - 30)
                                 ActiveDateParcelamento.Height = (.CellHeight + 10)
                                 ActiveDateParcelamento.Width = .CellWidth
                                 ActiveDateParcelamento.SetFocus
                          Case Else
                                 ComboFormaDePagamento.Visible = False
                                 ActiveDateParcelamento.Visible = False
                 End Select
                 
                 S_ToMarkRowsActive .Row, MSHFlexGridParcelamento
                 .Col = 0
          End With
End Sub

Private Sub TimerParcelamento_Timer()
       If lColorYesNot Then
          txtValorTotal.BackColor = &HE0E0E0
          txtValorTotal.ForeColor = &H0&
              
          txtTotalPago.BackColor = &HE0E0E0
          txtTotalPago.ForeColor = &H0&
              
          lColorYesNot = False
       Else
           txtValorTotal.BackColor = &H808080
           txtValorTotal.ForeColor = &HFFFF&
              
           txtTotalPago.BackColor = &H808080
           txtTotalPago.ForeColor = &HFFFF&
              
           lColorYesNot = True
       End If
End Sub

Rem *** TO DIVIDE IN LINE THE VALUES *****************************
Public Sub S_ToDivideInLine(aString As String, aSizeString As Integer)
       Dim SizeString As Integer
       Dim OneLine As String
       
       If Trim(aString) = vbNullString Then Exit Sub
       If aSizeString = 0 Then Exit Sub
       
       Let pExtensiveLineOne = vbNullString
       Let pExtensiveLineTwo = vbNullString
       
       If Len(aString) > aSizeString Then
          Let OneLine = Left$(aString, aSizeString)
          Let pExtensiveLineOne = Left$(Left$(OneLine, InStrRev(OneLine, " ", True)) & String$(aSizeString, IniCheckComplement), aSizeString)
          Let pExtensiveLineTwo = Left$(Mid$(aString, InStrRev(Left$(aString, aSizeString), " ", True), Len(aString)) & String$(aSizeString, IniCheckComplement), aSizeString)
       Else
          Let pExtensiveLineOne = Left$(aString & String$(aSizeString, IniCheckComplement), aSizeString)
          Let pExtensiveLineTwo = String$(aSizeString, IniCheckComplement)
       End If
End Sub

Rem *** TRANSPORMA A DATA EM DATA EXTENDIDA **********************************************
Public Function F_DateExtense(data As Date)
       Dim FormatData As String
       Let FormatData = Format(data, "Long Date")
       F_DateExtense = "São Paulo, " + Right(FormatData, Len(FormatData) - InStr(FormatData, ","))
End Function
Rem **************************************************************************************

Rem *** RETORNA O MES POR EXTENSO **********************************************
Public Function F_ExtractsMonth(argData As Date) As String
       F_ExtractsMonth = Choose(Month(argData), "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro")
End Function
Rem ******************************************************************************
