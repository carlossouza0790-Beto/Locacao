VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form FinanceiroGerarRemessa 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Gerar Remessa"
   ClientHeight    =   8295
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   18270
   Icon            =   "Financeiro_GerarRemessas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8295
   ScaleWidth      =   18270
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame2 
      Caption         =   "Seleção"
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
      Height          =   1335
      Left            =   4080
      TabIndex        =   12
      Top             =   6840
      Width           =   3855
      Begin VB.OptionButton OptCarregarBoletos 
         Caption         =   "Todos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Index           =   0
         Left            =   840
         MaskColor       =   &H00404040&
         TabIndex        =   15
         Top             =   240
         Width           =   2775
      End
      Begin VB.OptionButton OptCarregarBoletos 
         Caption         =   "Enviados"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Index           =   1
         Left            =   840
         MaskColor       =   &H00404040&
         TabIndex        =   14
         Top             =   480
         Width           =   2775
      End
      Begin VB.OptionButton OptCarregarBoletos 
         Caption         =   "Não Enviados"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Index           =   2
         Left            =   840
         MaskColor       =   &H00404040&
         TabIndex        =   13
         Top             =   840
         Value           =   -1  'True
         Width           =   2775
      End
   End
   Begin VB.Frame FrameDate 
      Caption         =   "Periodo"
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
      Height          =   1335
      Left            =   240
      TabIndex        =   2
      Top             =   6840
      Width           =   3735
      Begin rdActiveDate.ActiveDate ActiveDateInicial 
         Height          =   315
         Left            =   2160
         TabIndex        =   3
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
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
      Begin rdActiveDate.ActiveDate ActiveDateFinal 
         Height          =   315
         Left            =   2160
         TabIndex        =   4
         Top             =   840
         Width           =   1455
         _ExtentX        =   2566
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
      Begin VB.Label LabelImpression 
         AutoSize        =   -1  'True
         Caption         =   "Informe a data Inicial:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   1935
      End
      Begin VB.Label LabelImpression 
         AutoSize        =   -1  'True
         Caption         =   "Informe a data Final:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Index           =   4
         Left            =   240
         TabIndex        =   5
         Top             =   840
         Width           =   1815
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Gerar Remessa"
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
      Height          =   6855
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   16335
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridGerarRemessa 
         Height          =   6375
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   16095
         _ExtentX        =   28390
         _ExtentY        =   11245
         _Version        =   393216
         AllowUserResizing=   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   735
      Index           =   0
      Left            =   16560
      TabIndex        =   7
      ToolTipText     =   "Sair da Remessa"
      Top             =   2040
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   1296
      Caption         =   "Sair          "
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Financeiro_GerarRemessas.frx":0C9A
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   735
      Index           =   2
      Left            =   16560
      TabIndex        =   8
      ToolTipText     =   "Pesquisar Boletos"
      Top             =   120
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   1296
      Caption         =   "Consultar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Financeiro_GerarRemessas.frx":0E8C
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   735
      Index           =   1
      Left            =   16560
      TabIndex        =   9
      ToolTipText     =   "Gerar Remessa"
      Top             =   1080
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   1296
      Caption         =   "Gerar       "
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Financeiro_GerarRemessas.frx":1095
      BackColor       =   14215660
   End
   Begin SimpleCombo.Combo ComboBanco 
      Height          =   315
      Left            =   8160
      TabIndex        =   10
      ToolTipText     =   "Inform o Banco para o Financeiro"
      Top             =   7200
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
   Begin VB.Label LabelEstoque 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H8000000B&
      BackStyle       =   0  'Transparent
      Caption         =   "Banco:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   240
      Index           =   8
      Left            =   8160
      TabIndex        =   11
      Top             =   6960
      Width           =   630
   End
End
Attribute VB_Name = "FinanceiroGerarRemessa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstRemessas As New ADODB.Recordset
Dim rstRemessasVisualizacao As New ADODB.Recordset
Dim rstRemessasContratosVisualizacao As New ADODB.Recordset
Dim rstTempEquipamentos As New ADODB.Recordset
Dim cmdTempEquipamentos As New ADODB.Command
Dim IDFatura As Long
Dim aDiaFatura() As Integer
Dim lSave As Boolean
Dim LiFaturarID As ListItem
Dim axUltimaFatura As Long
Dim Celula As String
Dim Forloop As Integer
Dim TotalSelecionado As Double
Dim TotalFrete As Double
Dim TotalSeguro As Double
Dim TotalMedicao As Double
Dim TotalCalculado As Double
Dim Unitario As Double
Dim CountGrid As Integer
Dim TipoFinanceiro As String
Dim sqlUltimaFatura As String
Dim FlagDescricaoUnica As Boolean
Dim Contratos As String


Private Sub SCombos()
       
      S_Message "Carregando Bancos..."
               Dim rstBancos As New ADODB.Recordset
               Dim cmdBancos As New ADODB.Command
               
               Set cmdBancos.ActiveConnection = CnnConexao
               cmdBancos.CommandText = "Pesquisa_Bancos"
               Set rstBancos = cmdBancos.Execute(, Array(EmpresaID), adCmdStoredProc)
               With rstBancos
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComboBanco.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstBancos = Nothing
                    Set cmdBancos = Nothing
                 End With
        S_EndOFMessage

End Sub



Private Sub SCarregarDados()
        Dim CountForBar As Integer
        Dim Fatura As String
        Dim rstCarregarDados As New ADODB.Recordset
        Dim cmdCarregarDados As New ADODB.Command
         
       
        Set cmdCarregarDados.ActiveConnection = CnnConexao
            cmdCarregarDados.CommandText = "SPVendas_ReturnGerarRemessa"
        Set rstCarregarDados = cmdCarregarDados.Execute(, Array(ActiveDateInicial.Text, ActiveDateFinal.Text, ComboBanco.id), adCmdStoredProc)
      
        With rstCarregarDados
            S_Message "Carga de registro..."
                    STituloGrade
                    
                    If .RecordCount = 0 Then
                            S_ErroBox "Não há dados nos parametros escolhidos.", _
                                      "Informe os parametros novamente e clique em Carregar.", _
                                      "Validação de Faturamento"
                              Exit Sub
                    
                    Else
                            .MoveLast: .MoveFirst
                            Do While Not .EOF
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 0) = !ID_Financas
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 1) = IIf(IsNull(!ID_Financas), vbNullString, F_Zero(CStr(!ID_Financas), 5))
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 2) = IIf(IsNull(!DataBoleto), vbNullString, !DataBoleto)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 3) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 4) = IIf(IsNull(!Boleto), vbNullString, !Boleto)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 5) = IIf(IsNull(!Documento), vbNullString, !Documento)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 6) = IIf(IsNull(!Banco), vbNullString, !Banco)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 7) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 8) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                    MSHFlexGridGerarRemessa.TextMatrix(MSHFlexGridGerarRemessa.Rows - 1, 9) = IIf(IsNull(!Remessa), vbNullString, !Remessa)
                                    
                                    MSHFlexGridGerarRemessa.AddItem vbNullString
                            
                                   .MoveNext
                            Loop
                    End If
        End With
        S_EndOFMessage
        
End Sub


Private Sub SToExit()
        Unload Me
End Sub

Private Sub ActiveDateFinal_GotFocus()
        With ActiveDateFinal
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActiveDateFinal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboBanco.SetFocus
End Sub

Private Sub ActiveDateFinal_LostFocus()
        ActiveDateFinal.BackColor = IniColorLostFocus
End Sub

Private Sub ActiveDateInicial_GotFocus()
        With ActiveDateInicial
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActiveDateInicial_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ActiveDateFinal.SetFocus
End Sub

Private Sub ActiveDateInicial_LostFocus()
        ActiveDateInicial.BackColor = IniColorLostFocus
End Sub


Private Sub ComboBanco_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(2).SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_Message "Janela da Tabela de Remessas..."
                  Let VersaoWin = "Remessas"
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  Show
                  Me.Top = 60
                  S_BackColor Me
        
        S_Message "Títulos da grade..."
                STituloGrade
                SCombos
                ActiveDateInicial.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
                ActiveDateFinal.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
                ComboBanco.SetFocus
                  
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Erro ao carregar dados para Gerar Remessa.", _
                      "Informar o Suporte.", _
                      "Verificação de Tabelas..."
            SToExit
            Exit Sub
        
errGoForm_Load:
          Resume Next
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        
        rstRemessas.Close
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
        End Select
End Sub

Private Sub STituloGrade()
            With MSHFlexGridGerarRemessa
                       .Clear: .Rows = 2: .Cols = 10: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Receita": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Data Emissão": .ColWidth(2) = 1300: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Vencimento": .ColWidth(3) = 1200: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Boleto": .ColWidth(4) = 2000: .ColAlignment(4) = flexAlignLeftCenter
                       .Col = 5: .Text = "Documento": .ColWidth(5) = 1400: .ColAlignment(5) = flexAlignLeftCenter
                       .Col = 6: .Text = "Banco": .ColWidth(6) = 2500: .ColAlignment(6) = flexAlignLeftCenter
                       .Col = 7: .Text = "Cliente": .ColWidth(7) = 4000: .ColAlignment(7) = flexAlignLeftCenter
                       .Col = 8: .Text = "Valor": .ColWidth(8) = 1330: .ColAlignment(8) = flexAlignRightCenter
                       .Col = 9: .Text = "Remessa": .ColWidth(9) = 1300: .ColAlignment(9) = flexAlignLeftCenter
                      
                       .Row = 1: .Col = 2
            End With
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
          Select Case Index
                   Case 0: SToExit
                   Case 1
                   Case 2: SCarregarDados
         End Select
End Sub

Private Sub MSHFlexGridGerarRemessa_Click()

        Dim Forloop As Integer
      
        With MSHFlexGridGerarRemessa
               For Forloop = 0 To .Cols - 1
                    .Col = Forloop
                    .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                    .CellForeColor = vbBlack 'Muda a Cor da Letra
                    
               Next
        End With

End Sub





