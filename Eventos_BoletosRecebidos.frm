VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form EventosBoletosRecebidos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Boeltos Recebidos"
   ClientHeight    =   8130
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   15075
   Icon            =   "Eventos_BoletosRecebidos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8130
   ScaleWidth      =   15075
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameBoletos 
      Height          =   8895
      Left            =   0
      TabIndex        =   5
      Top             =   -120
      Width           =   15135
      Begin VB.Frame Frame8 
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
         Height          =   1935
         Left            =   120
         TabIndex        =   6
         Top             =   120
         Width           =   14895
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   735
            Index           =   1
            Left            =   11520
            TabIndex        =   7
            ToolTipText     =   "Pesquisar Lançamentos"
            Top             =   240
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
            Picture         =   "Eventos_BoletosRecebidos.frx":3AFA
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   735
            Index           =   2
            Left            =   11520
            TabIndex        =   8
            ToolTipText     =   "Retirar Filtro"
            Top             =   1080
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
            Picture         =   "Eventos_BoletosRecebidos.frx":3D03
            BackColor       =   14215660
         End
         Begin rdActiveDate.ActiveDate ActiveDateInicial 
            Height          =   315
            Left            =   4920
            TabIndex        =   9
            Top             =   1200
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
         Begin rdActiveDate.ActiveDate ActiveDateFinal 
            Height          =   315
            Left            =   6240
            TabIndex        =   10
            Top             =   1200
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
         Begin SimpleCombo.Combo ComboBanco 
            Height          =   315
            Left            =   240
            TabIndex        =   11
            ToolTipText     =   "Informe o Banco "
            Top             =   1200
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
         Begin SimpleCombo.Combo ComboCliente 
            Height          =   315
            Left            =   240
            TabIndex        =   12
            ToolTipText     =   "Informe o Cliente "
            Top             =   600
            Width           =   7335
            _ExtentX        =   12938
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
            Index           =   0
            Left            =   8760
            TabIndex        =   19
            ToolTipText     =   "Sair da Tela de Boletos"
            Top             =   600
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   1296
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
            Picture         =   "Eventos_BoletosRecebidos.frx":3EEC
            BackColor       =   14215660
         End
         Begin VB.Label Label3 
            Caption         =   "Cliente"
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
            Height          =   255
            Left            =   240
            TabIndex        =   15
            Top             =   360
            Width           =   735
         End
         Begin VB.Line Line3 
            X1              =   7560
            X2              =   7560
            Y1              =   1200
            Y2              =   1080
         End
         Begin VB.Line Line1 
            X1              =   4920
            X2              =   4920
            Y1              =   1200
            Y2              =   1080
         End
         Begin VB.Label labContasPagar 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Período de:"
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
            Index           =   2
            Left            =   5640
            TabIndex        =   14
            Top             =   960
            Width           =   1050
         End
         Begin VB.Line Line2 
            BorderStyle     =   3  'Dot
            X1              =   5660
            X2              =   4920
            Y1              =   1080
            Y2              =   1080
         End
         Begin VB.Line Line4 
            BorderStyle     =   3  'Dot
            X1              =   6720
            X2              =   7580
            Y1              =   1080
            Y2              =   1080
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
            Left            =   240
            TabIndex        =   13
            Top             =   960
            Width           =   630
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridBoletos 
         Height          =   5295
         Left            =   120
         TabIndex        =   16
         Top             =   2280
         Width           =   14850
         _ExtentX        =   26194
         _ExtentY        =   9340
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
      Begin VB.Label LblTotalRecebido 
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
         Height          =   255
         Left            =   13080
         TabIndex        =   18
         Top             =   7920
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Total Recebido: "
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
         Height          =   255
         Left            =   11280
         TabIndex        =   17
         Top             =   7920
         Width           =   2175
      End
   End
   Begin VB.Frame FrameBoleto 
      Caption         =   "Boletos"
      Height          =   7095
      Left            =   3720
      TabIndex        =   0
      Top             =   120
      Width           =   11415
      Begin VB.TextBox txtProtocoloRetornoImpressaoLote 
         Height          =   375
         Left            =   360
         TabIndex        =   3
         Top             =   6600
         Width           =   2295
      End
      Begin VB.TextBox txtRetorno 
         Height          =   5895
         Left            =   6120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   2
         Top             =   360
         Width           =   5055
      End
      Begin VB.TextBox txtTx2 
         Height          =   5895
         Left            =   240
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   360
         Width           =   5415
      End
      Begin VB.Label Label8 
         Caption         =   "Protocolo de Impressão"
         Height          =   255
         Left            =   360
         TabIndex        =   4
         Top             =   6360
         Width           =   2175
      End
   End
End
Attribute VB_Name = "EventosBoletosRecebidos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub SCombos()

     S_Message "Carregando Clientes..."
               Dim rstCombos As New ADODB.Recordset
               Dim cmdCombos As New ADODB.Command

               Set cmdCombos.ActiveConnection = CnnConexao
                   cmdCombos.CommandText = "Pesquisa_Clientes"
               Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
               With rstCombos
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComboCliente.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstCombos = Nothing
                    Set cmdCombos = Nothing
                 End With

      S_Message "Carregando Bancos..."
               Set cmdCombos.ActiveConnection = CnnConexao
                   cmdCombos.CommandText = "Pesquisa_Bancos"
               Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
               With rstCombos
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComboBanco.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstCombos = Nothing
                    Set cmdCombos = Nothing
                 End With
        S_EndOFMessage
End Sub

Private Sub FiltrarLctos()
   On Error GoTo ErroFiltrarLctos
                        Dim Consulta As String
                        Dim Parametro As String
                        Dim intX As Integer
                        Dim rstPesquisarEventos As New ADODB.Recordset
                        Dim cmdPesquisarEventos As New ADODB.Command

                        If ComboCliente.id = 0 And ComboBanco.id = 0 Then
                              Consulta = "SP_ReturnBoletosRecebidos"
                              Parametro = ActiveDateInicial.Text & "," & ActiveDateFinal.Text
                        End If

                        If ComboCliente.id > 0 Then
                             Consulta = "SP_ReturnBoletosRecebidosPorCliente"
                        End If
                        If ComboBanco.id > 0 Then
                             Consulta = "SP_ReturnBoletosRecebidosPorBanco"
                        End If

                        'If Parametro = "" Then
                        '   MsgBox "Nenhum parametro definido. Escolha um campo para efetuar a pesquisa", vbExclamation, "Consistencia de Pesquisa"
                        '   Exit Sub
                        'End If

                        Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                            cmdPesquisarEventos.CommandText = Consulta
                        If ComboCliente.id = 0 And ComboBanco.id = 0 Then
                             Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(ActiveDateInicial.Text, ActiveDateFinal.Text), adCmdStoredProc)
                        End If
                        If ComboCliente.id > 0 Then
                            Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(ActiveDateInicial.Text, ActiveDateFinal.Text, ComboCliente.id), adCmdStoredProc)
                        End If
                        If ComboBanco.id > 0 Then
                            Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(ActiveDateInicial.Text, ActiveDateFinal.Text, ComboBanco.id), adCmdStoredProc)
                        End If
                        LblTotalRecebido.Caption = 0
                        With rstPesquisarEventos
                             STitle
                             If .RecordCount > 0 Then
                                Do While Not .EOF
                                         If Not IsNull(!ID_Boleto) Then
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 0) = !ID_Boleto
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 1) = !DataCadastro
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 3) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 4) = IIf(IsNull(!NumeroFatura), "AVULSO", !NumeroFatura)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 5) = IIf(IsNull(!NossoNumero), vbNullString, !NossoNumero)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 6) = IIf(IsNull(!Valor), vbNullString, Format(!Valor, cMaskCurrency))
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 7) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 8) = IIf(IsNull(!DataRecebimento), vbNullString, !DataRecebimento)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 9) = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 10) = IIf(IsNull(!ID_Integracao), vbNullString, !ID_Integracao)
                                                S_FlexGridColor MSHFlexGridBoletos
                                                MSHFlexGridBoletos.AddItem vbNullString
                                         End If
                                         LblTotalRecebido.Caption = LblTotalRecebido.Caption + !Valor
                                         .MoveNext
                                Loop
                             End If
                        End With
                        LblTotalRecebido.Caption = Format(LblTotalRecebido.Caption, cMaskCurrency)
                        Exit Sub
                        
ErroFiltrarLctos:
            S_ErroBox "Problemas ao carregar as informações dos Boletos", _
                      "Entre em contato com o Suporte", _
                      "Validações de Campos"
End Sub
Private Sub DesfazerFiltro()
        STitle
        ComboCliente.SetFocus
End Sub

Private Sub STitle()
        S_Message "Montando Grid de Eventos..."
        With MSHFlexGridBoletos
             .Clear: .Rows = 2: .Cols = 11: .Row = 0
             .Col = 0: .Text = "": .ColWidth(0) = 0
             .Col = 1: .Text = "Data": .ColWidth(1) = 1100: .ColAlignment(1) = flexAlignCenterCenter  ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 2: .Text = "Cliente": .ColWidth(2) = 3500: .ColAlignment(2) = flexAlignLeftCenter ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 3: .Text = "Obra": .ColWidth(3) = 3280: .ColAlignment(3) = flexAlignLeftCenter    ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 4: .Text = "Fatura": .ColWidth(4) = 900: .ColAlignment(4) = flexAlignLeftCenter   ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 5: .Text = "Nosso Numero": .ColWidth(5) = 1400: .ColAlignment(5) = flexAlignLeftCenter  ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 6: .Text = "Valor": .ColWidth(6) = 1100: .ColAlignment(6) = flexAlignRightCenter   ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 7: .Text = "Vcto.": .ColWidth(7) = 1100: .ColAlignment(7) = flexAlignLeftCenter    ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 8: .Text = "Recebimento": .ColWidth(8) = 1200: .ColAlignment(8) = flexAlignLeftCenter    ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 9: .Text = "Status": .ColWidth(9) = 1250: .ColAlignment(9) = flexAlignCenterCenter ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 10: .Text = "Status": .ColWidth(10) = 0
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
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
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
          If KeyAscii = vbKeyReturn Then ActiveDateInicial.SetFocus
End Sub

Private Sub ComboCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboBanco.SetFocus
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
        S_CenterFormsSon HBSLoc, Me, 800
        S_BackColor Me
        Me.Top = 60
        Show
        SCombos
        STitle
        ActiveDateInicial.Text = CDate(Date - 30)  '  "01/01/" & Year(Date)
        ActiveDateFinal.Text = Date
        ComboCliente.SetFocus
        
errGoForm_Load:
    S_EndOFMessage
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
               Case 0: SToExit
               Case 1: FiltrarLctos
               Case 2: DesfazerFiltro
        End Select
End Sub



















