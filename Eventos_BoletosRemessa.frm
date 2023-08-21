VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form EventosBoletosRemessa 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Gerar Remessa"
   ClientHeight    =   7710
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   13140
   Icon            =   "Eventos_BoletosRemessa.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7710
   ScaleWidth      =   13140
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameGerarRemessa 
      Height          =   7815
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   13095
      Begin VB.CheckBox ChkMarcarTodos 
         Caption         =   "Marcar Todos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   240
         TabIndex        =   1
         Top             =   1320
         Width           =   1575
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   3
         Left            =   7560
         TabIndex        =   2
         ToolTipText     =   "Gerar Remessa"
         Top             =   6600
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1508
         Caption         =   "Gerar Remessa"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_BoletosRemessa.frx":0E42
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   4
         Left            =   10440
         TabIndex        =   3
         ToolTipText     =   "Sair Sem Gerar Remessa"
         Top             =   6600
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1508
         Caption         =   "Sair da Remessa"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_BoletosRemessa.frx":115C
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin rdActiveDate.ActiveDate ActDataRemessaInicial 
         Height          =   315
         Left            =   6720
         TabIndex        =   4
         Top             =   840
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
      Begin rdActiveDate.ActiveDate ActDataRemessaFinal 
         Height          =   315
         Left            =   8760
         TabIndex        =   5
         Top             =   840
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridRemessa 
         Height          =   4215
         Left            =   120
         TabIndex        =   6
         Top             =   2280
         Width           =   12855
         _ExtentX        =   22675
         _ExtentY        =   7435
         _Version        =   393216
         ForeColorFixed  =   8388608
         Appearance      =   0
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin SimpleCombo.Combo ComboBancoRemessa 
         Height          =   315
         Left            =   240
         TabIndex        =   7
         ToolTipText     =   "Inform o Banco para o Financeiro"
         Top             =   840
         Width           =   4095
         _ExtentX        =   7223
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
         Height          =   735
         Index           =   1
         Left            =   10920
         TabIndex        =   12
         ToolTipText     =   "Pesquisar Lançamentos"
         Top             =   480
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   1296
         Caption         =   "Pesquisar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_BoletosRemessa.frx":12BB
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   2
         Left            =   10920
         TabIndex        =   13
         ToolTipText     =   "Retirar Filtro"
         Top             =   1320
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   1296
         Caption         =   "Limpar Dados"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_BoletosRemessa.frx":210D
         BackColor       =   14215660
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Gerar Remessa"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   360
         Index           =   20
         Left            =   2880
         TabIndex        =   11
         Top             =   120
         Width           =   6045
      End
      Begin VB.Label labContasPagar 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Boletos Emitidos no Período de:"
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
         Left            =   6720
         TabIndex        =   10
         Top             =   480
         Width           =   3120
      End
      Begin VB.Label labContasPagar 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "a"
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
         Left            =   8520
         TabIndex        =   9
         Top             =   840
         Width           =   120
      End
      Begin VB.Label labContasPagar 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Banco:"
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
         Index           =   3
         Left            =   240
         TabIndex        =   8
         Top             =   600
         Width           =   690
      End
   End
End
Attribute VB_Name = "EventosBoletosRemessa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim FSO As New FileSystemObject
Dim rstRemessa As New ADODB.Recordset
Dim CountAll As Integer
Dim Transacao As String
Dim Flag As Boolean
Dim VersaoWin As String
Dim CountControl As Integer
Dim Wy As Integer
Dim Forloop As Integer
Dim DadosCliente As String
Dim Erro As String
Dim ValorBoleto As String
Dim Agencia As String
Dim Carteira As String
Dim ContaCorrente As String
Dim NossoNumero As Long
Dim NomeCliente As String
Dim CNPJ As String
Dim IE As String
Dim Endereco As String
Dim numero As String
Dim Complemento As String
Dim Cep As String
Dim Cidade As String
Dim Bairro As String
Dim Estado As String


Private Sub SCombos()
        Dim rstCombos As New ADODB.Recordset
        Dim cmdCombos As New ADODB.Command

        Set cmdCombos.ActiveConnection = CnnConexao
            cmdCombos.CommandText = "Pesquisa_Bancos"
        Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
        With rstCombos
           If .RecordCount > 0 Then
              .MoveLast: .MoveFirst
              ComboBancoRemessa.DataArray = .GetRows(.RecordCount)
           End If
           .Close
           Set rstCombos = Nothing
           Set cmdCombos = Nothing
        End With
        S_EndOFMessage
End Sub


Private Function FConsisteDadosRemessa(aField As String) As Boolean
        
        
        Let Flag = True
        
        Select Case aField
               Case "Banco"
                    If Trim(ComboBancoRemessa.ID) = 0 Then
                          S_ErroBox "Banco não informado para gerar a Remessa", _
                                    "Informe um banco para gerar a Remessa", _
                                    "Validações de Campos"
                          Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case aField
                  Case "Banco": ComboBancoRemessa.SetFocus
           End Select
        End If
        FConsisteDadosRemessa = Flag


End Function

Private Sub SGerarRemessa()
          Dim Header As String
          Dim Data As String
          Dim Trailler As String
          Dim Transacao As String
          Dim UltimoRegistro As Integer
          Dim CountDetalhes As Integer

          Set rstRemessa = CreateObject("ADODB.RecordSet")
          Set rstRemessa.ActiveConnection = CnnConexao
          
          rstRemessa.Open "Select * From Eventos_BoletosRemessa", , adOpenKeyset, adCmdTable


          Dim rstBanco As New ADODB.Recordset
          Dim cmdBanco As New ADODB.Command
             
          Set cmdBanco.ActiveConnection = CnnConexao
              cmdBanco.CommandText = "SP_ReturnBoletosBanco"
          Set rstBanco = cmdBanco.Execute(, ComboBancoRemessa.ID, adCmdStoredProc)
          If rstBanco.RecordCount > 0 Then
                    If Not FConsisteDadosRemessa("Numero") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("Nome") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("Agencia") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("Conta") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("CodigoCedente") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("InicioNossoNumero") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("SequenciaArquivoRemessa") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("DiasProtesto") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("Carteira") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("Multa") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("DataLimite") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("JurosDiarios") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("LocalPagamento") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("InformacaoCaixa1") Then GoTo ErrDadosRemessa
                    If Not FConsisteDadosRemessa("PathArquivoRemessa") Then GoTo ErrDadosRemessa
                                        
             
          End If

           Dim Remessa As String
           Dim caminho As String
           Data = Mid(Date, 1, 2) + Mid(Date, 4, 2) & Mid(Date, 9, 2)
           caminho = "C:\VB6\Fontes\Locacao\Ativa\Boletos\BoletoArquivos\" & CStr(NossoNumero) + "_" + CStr(Year(Date)) + CStr(Month(Date)) + CStr(Day(Date)) + ".txt"
           Header = "01REMESSA01COBRANCA0000000000000000000" & Left(EmpresaNome, 30) & "237Bradesco" & Data & "        MX" & F_Zero(rstBanco!SequenciaArquivoRemessa, 7) & Space(277) & "000001"
                                                
            Dim CountGrid As Integer
            ReDim arrayLinhas(1)
           'registros
            With MSHFlexGridRemessa
                 For CountDetalhes = 1 To .Rows - 1
                         .Col = 1
                         .Row = CountGrid
                         If .CellBackColor = vbGreen Then
                            '   CnnConexao.Execute "Insert into Temp_Remessa (IdentificacaoRegistro,IdentificacaoEmpresa, CodigoBanco, Multa, "
                           '    arrayLinhas(CountDetalhes) = "1" & Space(20) & "0" & Mid(rstBanco!Carteira, 1, 2) & Mid(rstBanco!Agencia, 1, 5) & F_Zero(Mid(rstBanco!ContaCorrente, 1, 7), 7) & rght(rstBanco!ContaCorrente, 1) & rstBanco!InicioNossoNumero &
                               
                         End If
                 Next
           End With
                                                
           Trailler = "9" & Space(393) & UltimoRegistro
                             
           If FSO.FileExists(caminho) Then
               FSO.DeleteFile caminho
           End If
            
          ' pastaGravacao = caminho
          ' ArquivoRemessa = FreeFile
          ' Open pastaGravacao For Output As #ArquivoRemessa
          '       Print #ArquivoRemessa, ParametroRemessa
          ' Close #ArquivoRemessa

           'CBDDMM??.REM
           Exit Sub
           
ErrDadosRemessa:
      MsgBox "Remessa não gerada, faltam informações no Banco!!!", vbExclamation + vbOKOnly, "Remessa"
           
End Sub
Private Sub S_MontaProcessos(ByRef arr() As String)
        Dim proximaLinha As Long
        
On Error GoTo errMontaProcesso

        proximaLinha = UBound(arr) + 1
        
        ReDim Preserve arr(UBound(arr) + 1)
       
        arr(proximaLinha) = ""
        
        
        Exit Sub
        
errMontaProcesso:
          
End Sub

Private Sub SFiltraLactoRemessa()
                        On Error GoTo ErrFiltrarRemessa

                        Dim Consulta As String
                        Dim Parametro As String
                        Dim rstEventosRemessa As New ADODB.Recordset
                        Dim cmdEventosRemessa As New ADODB.Command
                        
                        If ActDataRemessaInicial.Text = "" Or ActDataRemessaFinal.Text = "" Then
                           MsgBox "Nenhum periodo definido. Escolha as datas efetuar a pesquisa", vbExclamation, "Consistencia de Pesquisa"
                           Exit Sub
                        End If
                        
                        Set cmdEventosRemessa.ActiveConnection = CnnConexao
                            cmdEventosRemessa.CommandText = "SP_ReturnBoletosEmitidos"
                        Set rstEventosRemessa = cmdEventosRemessa.Execute(, Array(ActDataRemessaInicial.Text, ActDataRemessaFinal.Text), adCmdStoredProc)
                        
                        With rstEventosRemessa
                             STitleRemessa
                             If .RecordCount > 0 Then
                                Do While Not .EOF
                                         MSHFlexGridRemessa.TextMatrix(MSHFlexGridRemessa.Rows - 1, 0) = !ID_Boleto
                                         MSHFlexGridRemessa.TextMatrix(MSHFlexGridRemessa.Rows - 1, 1) = !ID_Orcamento
                                         MSHFlexGridRemessa.TextMatrix(MSHFlexGridRemessa.Rows - 1, 2) = IIf(IsNull(!DataEmissao), vbNullString, !DataEmissao)
                                         MSHFlexGridRemessa.TextMatrix(MSHFlexGridRemessa.Rows - 1, 3) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                         MSHFlexGridRemessa.TextMatrix(MSHFlexGridRemessa.Rows - 1, 4) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                         MSHFlexGridRemessa.TextMatrix(MSHFlexGridRemessa.Rows - 1, 5) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                         MSHFlexGridRemessa.TextMatrix(MSHFlexGridRemessa.Rows - 1, 6) = IIf(IsNull(!Valor), vbNullString, Format(!Valor, cMaskCurrency))
                                         MSHFlexGridRemessa.AddItem vbNullString
                                         .MoveNext
                                Loop
                             End If
                        End With
ErrFiltrarRemessa:
            S_EndOFMessage
End Sub
Private Sub DesfazerFiltro()
          ChkMarcarTodos.Value = 0
          STitleRemessa
          ComboBancoRemessa.SetFocus
End Sub
Private Sub STitleRemessa()

        With MSHFlexGridRemessa
             .Clear: .Rows = 2: .Cols = 7: .Row = 0
             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
             .Col = 1: .Text = "Pedido": .ColWidth(1) = 800: .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .Text = "Data": .ColWidth(2) = 1200: .ColAlignment(2) = flexAlignCenterCenter
             .Col = 3: .Text = "Cliente": .ColWidth(3) = 4800: .ColAlignment(3) = flexAlignLeftCenter
             .Col = 4: .Text = "Obra": .ColWidth(4) = 3580: .ColAlignment(4) = flexAlignLeftCenter
             .Col = 5: .Text = "Vencimento": .ColWidth(5) = 1200: .ColAlignment(5) = flexAlignCenterCenter
             .Col = 6: .Text = "Valor": .ColWidth(6) = 1200: .ColAlignment(6) = flexAlignRightCenter
        End With
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub ActDataRemessaFinal_GotFocus()
        With ActDataRemessaFinal
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActDataRemessaFinal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SFiltraLactoRemessa
End Sub

Private Sub ActDataRemessaFinal_LostFocus()
        ActDataRemessaFinal.BackColor = IniColorLostFocus
End Sub

Private Sub ActDataRemessaInicial_GotFocus()
        With ActDataRemessaInicial
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With

End Sub
Private Sub ActDataRemessaInicial_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ActDataRemessaFinal.SetFocus
End Sub

Private Sub ActDataRemessaInicial_LostFocus()
         ActDataRemessaInicial.BackColor = IniColorLostFocus
End Sub

Private Sub ChkMarcarTodos_Click()
        Dim CountDetalhes As Integer
        If ChkMarcarTodos.Value Then
                  With MSHFlexGridRemessa
                          For CountDetalhes = 1 To .Rows - 1
                                  .Row = CountDetalhes
                                  For Forloop = 0 To .Cols - 1
                                       .Col = Forloop
                                       .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                                       .CellForeColor = vbBlack 'Muda a Cor da Letra
                                  Next
                          Next
                 End With
        Else
                  With MSHFlexGridRemessa
                          For CountDetalhes = 1 To .Rows - 1
                                  .Row = CountDetalhes
                                  For Forloop = 0 To .Cols - 1
                                       .Col = Forloop
                                       .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                                       .CellForeColor = vbBlack 'Muda a Cor da Letra
                                  Next
                          Next
                 End With
        End If
End Sub


Private Sub ComboBancoRemessa_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ActDataRemessaInicial.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_Message "Acionando Tela de Eventos..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  S_BackColor Me
                  Me.Top = 60
                  Show
                  
                  ActDataRemessaInicial.Text = Date
                  ActDataRemessaFinal.Text = Date
                  SCombos
                  STitleRemessa
                  ComboBancoRemessa.SetFocus
                  
        S_EndOFMessage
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
       
End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        Select Case Index
               Case 1: SFiltraLactoRemessa
               Case 2: DesfazerFiltro
               Case 3: SGerarRemessa
               Case 4: SToExit
        End Select
End Sub



Private Sub MSHFlexGridRemessa_Click()
        Dim Forloop As Integer
        With MSHFlexGridRemessa
               For Forloop = 0 To .Cols - 1
                    .Col = Forloop
                    .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                    .CellForeColor = vbBlack 'Muda a Cor da Letra
               Next
        End With
End Sub



