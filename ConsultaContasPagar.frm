VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ConsultaContasPagar 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consulta Contas a Pagar"
   ClientHeight    =   8610
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14880
   Icon            =   "ConsultaContasPagar.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8610
   ScaleWidth      =   14880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameConsulta 
      Height          =   8535
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14775
      Begin VB.Frame Frame8 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   2055
         Left            =   2040
         TabIndex        =   2
         Top             =   240
         Width           =   12615
         Begin VB.Frame FrameDate 
            ForeColor       =   &H00800000&
            Height          =   1215
            Left            =   120
            TabIndex        =   3
            Top             =   240
            Width           =   3615
            Begin rdActiveDate.ActiveDate actDateBegin 
               Height          =   315
               Left            =   2040
               TabIndex        =   4
               Top             =   240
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
            Begin rdActiveDate.ActiveDate actDateEndBegin 
               Height          =   315
               Left            =   2040
               TabIndex        =   5
               Top             =   720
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
               Caption         =   "Data Final:"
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
               Left            =   480
               TabIndex        =   7
               Top             =   720
               Width           =   1080
            End
            Begin VB.Label LabelImpression 
               AutoSize        =   -1  'True
               Caption         =   "Data Inicial:"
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
               Left            =   360
               TabIndex        =   6
               Top             =   240
               Width           =   1200
            End
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   1
            Left            =   10680
            TabIndex        =   8
            ToolTipText     =   "Pesquisar Clientes "
            Top             =   240
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   873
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
            Picture         =   "ConsultaContasPagar.frx":1CFA
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   2
            Left            =   10680
            TabIndex        =   9
            ToolTipText     =   "Retirar Filtro"
            Top             =   840
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   873
            Caption         =   "Retirar Filtro"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "ConsultaContasPagar.frx":1F03
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   0
            Left            =   10680
            TabIndex        =   10
            ToolTipText     =   "Sair da consulta"
            Top             =   1440
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   873
            Caption         =   "Sair             "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "ConsultaContasPagar.frx":20EC
            BackColor       =   14215660
         End
         Begin SimpleCombo.Combo ComboFornecedor 
            Height          =   315
            Left            =   3840
            TabIndex        =   11
            Top             =   480
            Width           =   6135
            _ExtentX        =   10821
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
         Begin VB.Label Label3 
            Caption         =   "Fornecedor"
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
            Left            =   3840
            TabIndex        =   12
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.TextBox txtTotal 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   12600
         MaxLength       =   10
         TabIndex        =   1
         Tag             =   "N"
         Top             =   8040
         Width           =   2055
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridConsultas 
         Height          =   5535
         Left            =   120
         TabIndex        =   13
         Top             =   2400
         Width           =   14535
         _ExtentX        =   25638
         _ExtentY        =   9763
         _Version        =   393216
         ForeColorFixed  =   8388608
         ScrollBars      =   2
         AllowUserResizing=   1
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
      Begin VB.Label lblCorStatus 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   16
         Top             =   8160
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label LblMensagem 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Contas a Pagar em Atraso"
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
         Height          =   435
         Left            =   360
         TabIndex        =   15
         Top             =   8160
         Visible         =   0   'False
         Width           =   3735
      End
      Begin VB.Image Image2 
         Height          =   1815
         Left            =   120
         Picture         =   "ConsultaContasPagar.frx":22E0
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Total:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   11520
         TabIndex        =   14
         Top             =   8040
         Width           =   1335
      End
   End
End
Attribute VB_Name = "ConsultaContasPagar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub SCombos()
                  Dim rstCombos As New ADODB.Recordset
                  Dim cmdCombos As New ADODB.Command
                  Dim CountRegister As Long
                  
                  Set cmdCombos.ActiveConnection = CnnConexao
                      cmdCombos.CommandText = "Pesquisa_Fornecedores"
                  Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
                  
                  With rstCombos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboFornecedor.Clear
                          ComboFornecedor.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set cmdCombos = Nothing
                       Set rstCombos = Nothing
                  End With
       
End Sub

Private Sub FiltrarLctos()

                        On Error GoTo ErrFiltrar
 
                        If ComboFornecedor.id < 1 And actDateBegin.Text = "" And actDateEndBegin.Text = "" Then
                              MsgBox "Campos para pesquisa não preenchidos. Defina o que deseja pesquisar. ", vbExclamation, "Consistencia de Pesquisa"
                              Exit Sub
                        End If
 
                        Dim Parametro As String
                        Dim rstPesquisarEventos As New ADODB.Recordset
                        Dim cmdPesquisarEventos As New ADODB.Command
                       
                        If ComboFornecedor.id > 0 Then
                             SqlView = "SP_ReturnConsultaDespesasAbertasPorFornecedor"
                        Else
                             SqlView = "SP_ReturnConsultaDespesasAbertasPorVencimento"
                        End If
                        
                        If ComboFornecedor.id > 0 Then
                                Parametro = ComboFornecedor.Text
                        Else
                                Parametro = actDateBegin.Text
                        End If
                        If Parametro = "" Then
                           MsgBox "Nenhum parametro definido. Escolha um campo para efetuar a pesquisa", vbExclamation, "Consistencia de Pesquisa"
                           Exit Sub
                        End If
                        
                        Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                            cmdPesquisarEventos.CommandText = SqlView
                        If ComboFornecedor.id > 0 Then
                             Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(ComboFornecedor.id, actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                        Else
                              Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                        End If
                        
                        With rstPesquisarEventos
                             STitle
                             txtTotal.Text = 0
                             If .RecordCount > 0 Then
                                Do While Not .EOF
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Financas
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = F_Zero(!ID_Financas, 5)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Documento), vbNullString, !Documento)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!NotaFiscal), vbNullString, !NotaFiscal)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = IIf(IsNull(!Valor), 0, Format(!Valor, cMaskCurrency))
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 8) = IIf(!FlagStatus, "PAGO", "A PAGAR")
                                        S_FlexGridColor MSHFlexGridConsultas
                                        If Format(Date, "yyyy/mm/dd") > Format(!DataVencimento, "yyyy/mm/dd") And Not !FlagStatus Then
                                                 LblMensagem.Visible = True
                                                 lblCorStatus.Visible = True
                                                 lblCorStatus.BackColor = RGB(255, 140, 0)
                                                 If (MSHFlexGridConsultas.Rows - 1) >= 1 Then
                                                      For intX = 0 To MSHFlexGridConsultas.Cols - 1
                                                             MSHFlexGridConsultas.Row = MSHFlexGridConsultas.Rows - 1
                                                             MSHFlexGridConsultas.Col = intX
                                                             MSHFlexGridConsultas.CellBackColor = RGB(255, 140, 0)
                                                      Next intX
                                                 End If
                                        End If
                                        MSHFlexGridConsultas.AddItem vbNullString
                                        txtTotal.Text = txtTotal.Text + !Valor
                                        .MoveNext
                                Loop
                             End If
                        End With
                        txtTotal.Text = Format(txtTotal.Text, cMaskCurrency)

ErrFiltrar:
         S_EndOFMessage
End Sub
Private Sub DesfazerFiltro()
          Dim Controles As Control
          For Each Controles In Me.Controls
              If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
          Next
          LblMensagem.Visible = False
          lblCorStatus.Visible = False
          STitle
          ComboFornecedor.id = 0
          actDateBegin.SetFocus
ErrorImport:
       S_EndOFMessage
End Sub

Private Sub STitle()
        With MSHFlexGridConsultas
            .Clear: .Rows = 2: .Cols = 9: .Row = 0
            .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
            .Col = 1: .Text = "Lancto.": .ColWidth(1) = 800: .ColAlignment(1) = flexAlignLeftCenter
            .Col = 2: .Text = "Fornecedor": .ColWidth(2) = 5680: .ColAlignment(2) = flexAlignLeftCenter
            .Col = 3: .Text = "Data": .ColWidth(3) = 1300: .ColAlignment(3) = flexAlignCenterCenter
            .Col = 4: .Text = "Vencimento": .ColWidth(4) = 1300: .ColAlignment(4) = flexAlignCenterCenter
            .Col = 5: .Text = "Documento": .ColWidth(5) = 1300: .ColAlignment(5) = flexAlignLeftCenter
            .Col = 6: .Text = "Nota": .ColWidth(6) = 1300: .ColAlignment(6) = flexAlignLeftCenter
            .Col = 7: .Text = "Valor": .ColWidth(7) = 1300: .ColAlignment(7) = flexAlignRightCenter
            .Col = 8: .Text = "Status": .ColWidth(8) = 1300: .ColAlignment(8) = flexAlignLeftCenter
        End With
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Function FInicializador(aField As String) As Boolean
        Dim Flag As Boolean
        Let Flag = True
End Function

Private Sub ComboFornecedorSqlView_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
End Sub

       

Private Sub actDateBegin_GotFocus()
        actDateBegin.SelLength = Len(actDateBegin.Text)
        actDateBegin.BackColor = IniColorGoFocus
End Sub

Private Sub actDateBegin_KeyPress(KeyAscii As Integer)
        On Error GoTo errGoToDateBegin
        If KeyAscii = vbKeyReturn Then actDateEndBegin.SetFocus
        Exit Sub
errGoToDateBegin:
        S_EndOFMessage
End Sub

Private Sub actDateBegin_LostFocus()
        actDateBegin.BackColor = IniColorLostFocus
End Sub

Private Sub actDateEndBegin_GotFocus()
        actDateEndBegin.SelLength = Len(actDateEndBegin.Text)
        actDateEndBegin.BackColor = IniColorGoFocus
End Sub

Private Sub actDateEndBegin_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboFornecedor.SetFocus
End Sub

Private Sub actDateEndBegin_LostFocus()
        actDateEndBegin.BackColor = IniColorLostFocus
End Sub
Private Sub ComboFornecedor_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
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
        STitle
        SCombos
        actDateBegin.Text = "01/01/" & Right(Date, 4)
        actDateEndBegin.Text = Date
        actDateBegin.SetFocus
            
errGoForm_Load:
        S_EndOFMessage
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 0: SToExit
               Case 1: FiltrarLctos
               Case 2: DesfazerFiltro
        End Select
End Sub


Private Sub MSHFlexGridConsultas_DblClick()
        'If MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0) <> vbNullString Then
        '        FinanceiroFinanceiro.txtAutomaticoGrade.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
        'End If
        With MSHFlexGridConsultas
             If .TextMatrix(.Row, 0) = "" Then Exit Sub
             FinanceiroFinanceiro.FrameFinancas(3).Visible = False
             FinanceiroFinanceiro.FrameFinancas(0).Visible = True
             pFinanceiroOperation = False
             FinanceiroFinanceiro.txtAutomaticoGrade.Text = .TextMatrix(.Row, 0)
        End With
End Sub



