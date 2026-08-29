VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Eventos_ExportarPedidos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Exportar Pedidos para o Mobile"
   ClientHeight    =   8595
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   17520
   Icon            =   "Eventos_ExportarMobile.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8595
   ScaleWidth      =   17520
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameConsulta 
      Height          =   8535
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   17535
      Begin VB.ComboBox CmbAcao 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   315
         Left            =   480
         TabIndex        =   11
         Top             =   3360
         Visible         =   0   'False
         Width           =   2775
      End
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
         Height          =   2175
         Left            =   2040
         TabIndex        =   1
         Top             =   120
         Width           =   15375
         Begin VB.Frame Frame1 
            ForeColor       =   &H00800000&
            Height          =   735
            Left            =   120
            TabIndex        =   15
            Top             =   1320
            Width           =   3615
            Begin rdActiveDate.ActiveDate ActDataAgendada 
               Height          =   315
               Left            =   1560
               TabIndex        =   16
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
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
               Caption         =   "Agendar para:"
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
               Left            =   120
               TabIndex        =   17
               Top             =   240
               Width           =   1410
            End
         End
         Begin VB.Frame FrameDate 
            ForeColor       =   &H00800000&
            Height          =   1095
            Left            =   120
            TabIndex        =   2
            Top             =   240
            Width           =   3615
            Begin rdActiveDate.ActiveDate actDateBegin 
               Height          =   315
               Left            =   1560
               TabIndex        =   3
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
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
               Left            =   1560
               TabIndex        =   13
               Top             =   600
               Width           =   1575
               _ExtentX        =   2778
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   4
               Left            =   120
               TabIndex        =   14
               Top             =   600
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   3
               Left            =   120
               TabIndex        =   4
               Top             =   240
               Width           =   1200
            End
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   1
            Left            =   10680
            TabIndex        =   5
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
            Picture         =   "Eventos_ExportarMobile.frx":3AFA
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   2
            Left            =   10680
            TabIndex        =   6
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
            Picture         =   "Eventos_ExportarMobile.frx":3D03
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   0
            Left            =   10680
            TabIndex        =   7
            ToolTipText     =   "Sair"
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
            Picture         =   "Eventos_ExportarMobile.frx":3EEC
            BackColor       =   14215660
         End
         Begin SimpleCombo.Combo ComboCliente 
            Height          =   315
            Left            =   3840
            TabIndex        =   8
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
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   1215
            Index           =   3
            Left            =   12720
            TabIndex        =   12
            ToolTipText     =   "Enviar Dados para Hibridus Mobile"
            Top             =   240
            Width           =   2535
            _ExtentX        =   4471
            _ExtentY        =   2143
            Caption         =   "Enviar Dados Mobile"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Eventos_ExportarMobile.frx":40E0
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
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   3840
            TabIndex        =   9
            Top             =   240
            Width           =   1335
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid 
         Height          =   6015
         Left            =   120
         TabIndex        =   10
         Top             =   2400
         Width           =   17295
         _ExtentX        =   30506
         _ExtentY        =   10610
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
      Begin VB.Image Image2 
         Height          =   1815
         Left            =   120
         Picture         =   "Eventos_ExportarMobile.frx":42C9
         Top             =   360
         Width           =   1815
      End
   End
End
Attribute VB_Name = "Eventos_ExportarPedidos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CountAll As Integer
Dim WhereIm As Boolean
Dim CountControl As Integer
Dim Wy As Integer
Dim Forloop As Integer

Private Sub SCombos()
    S_Message "Carregando Clientes..."
                  Dim rstCombos As New ADODB.Recordset
                  Dim cmdCombos As New ADODB.Command
                  Dim CountRegister As Long
                  
                  Set cmdCombos.ActiveConnection = CnnConexao
                      cmdCombos.CommandText = "SPReturn_CadastroCliente"
                  Set rstCombos = cmdCombos.Execute(, Array(EmpresaID), adCmdStoredProc)
                  
                  With rstCombos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboCliente.Clear
                          comboCliente.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set cmdCombos = Nothing
                       Set rstCombos = Nothing
                  End With
                  
                   With CmbAcao
                         .Clear
                         .AddItem "ENTREGA"
                         .AddItem "RETIRADA"
                         .AddItem "SUBSTITUIÇÃO"
                         .AddItem "NENHUMA"
                         .Text = "ENTREGA"
                  End With
       
End Sub

Private Sub FiltrarLctos()

                        On Error GoTo ErrFiltrar
 
                        If comboCliente.id < 1 And actDateBegin.Text = "" And actDateEndBegin.Text = "" Then
                              MsgBox "Campos para pesquisa não preenchidos. Defina o que deseja pesquisar. ", vbExclamation, "Consistencia de Pesquisa"
                              Exit Sub
                        End If
 
                        Dim Consulta As String
                        Dim Parametro As String
                        Dim rstPesquisarEventos As New ADODB.Recordset
                        Dim cmdPesquisarEventos As New ADODB.Command
                       
                        If comboCliente.id > 0 Then
                             Consulta = "SP_ReturnMobilePedidosPorCliente"
                        Else
                             Consulta = "SP_ReturnMobilePedidos"
                        End If
                        
                        If comboCliente.id > 0 Then
                                Parametro = comboCliente.Text
                        Else
                                Parametro = actDateBegin.Text
                        End If
                        If Parametro = "" Then
                           MsgBox "Nenhum parametro definido. Escolha um campo para efetuar a pesquisa", vbExclamation, "Consistencia de Pesquisa"
                           Exit Sub
                        End If
                        
                        Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                            cmdPesquisarEventos.CommandText = Consulta
                        If comboCliente.id > 0 Then
                             Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(comboCliente.id, actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                        Else
                              Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                        End If
                        With rstPesquisarEventos
                             STitle
                             If .RecordCount > 0 Then
                                Do While Not .EOF
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Orcamento
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = !ID_Orcamento
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!DataInicioContrato), vbNullString, !DataInicioContrato)
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 7) = IIf(IsNull(!Endereco), 0, !Endereco)
                                        MSHFlexGrid.AddItem vbNullString
                                        .MoveNext
                                Loop
                             End If
                        End With
                        
                        
                        Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                            cmdPesquisarEventos.CommandText = "SP_ReturnMobileSubstituicoes"
                        Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                        With rstPesquisarEventos
                             If .RecordCount > 0 Then
                                Do While Not .EOF
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Substituicao
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = !ID_Substituicao
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!data), vbNullString, !data)
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = "Devolução"
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                        MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 7) = IIf(IsNull(!Endereco), 0, !Endereco)
                                        MSHFlexGrid.AddItem vbNullString
                                        .MoveNext
                                Loop
                             End If
                        End With

ErrFiltrar:
         S_EndOFMessage
End Sub
Private Sub DesfazerFiltro()
          Dim Controles As Control
          For Each Controles In Me.Controls
              If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
          Next
          STitle
          comboCliente.id = 0
          actDateBegin.SetFocus
          Exit Sub
        
trata_erro:
        MsgBox Err.Description
ErrorImport:
       S_EndOFMessage
End Sub

Private Sub STitle()
        With MSHFlexGrid
            .Clear: .Rows = 2: .Cols = 9: .Row = 0
            .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
            .Col = 1: .Text = "Pedido": .ColWidth(1) = 800: .ColAlignment(1) = flexAlignLeftCenter
            .Col = 2: .Text = "Data": .ColWidth(2) = 1300: .ColAlignment(2) = flexAlignCenterCenter
            .Col = 3: .Text = "Situação": .ColWidth(3) = 1300: .ColAlignment(3) = flexAlignCenterCenter
            .Col = 4: .Text = "Contrato": .ColWidth(4) = 1100: .ColAlignment(4) = flexAlignCenterCenter
            .Col = 5: .Text = "Cliente": .ColWidth(5) = 4000: .ColAlignment(5) = flexAlignLeftCenter
            .Col = 6: .Text = "Obra": .ColWidth(6) = 3520: .ColAlignment(6) = flexAlignLeftCenter
            .Col = 7: .Text = "Endereco": .ColWidth(7) = 3500: .ColAlignment(7) = flexAlignLeftCenter
            .Col = 8: .Text = "Ação": .ColWidth(8) = 1700: .ColAlignment(8) = flexAlignCenterCenter
        End With
        S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Function FInicializador(aField As String) As Boolean
        Dim Flag As Boolean
        Let Flag = True
End Function

Private Sub ComboClienteConsulta_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
End Sub

       


Private Sub ActDataAgendada_GotFocus()
        With ActDataAgendada
            .SelLength = Len(.Text)
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActDataAgendada_KeyPress(KeyAscii As Integer)
        On Error Resume Next
        If KeyAscii = vbKeyReturn Then comboCliente.SetFocus
End Sub

Private Sub v_LostFocus()
        ActDataAgendada.BackColor = IniColorLostFocus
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
        If KeyAscii = vbKeyReturn Then comboCliente.SetFocus
End Sub

Private Sub actDateEndBegin_LostFocus()
        actDateEndBegin.BackColor = IniColorLostFocus
End Sub


Private Sub CmbAcao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               With MSHFlexGrid
                    .TextMatrix(.Row, 8) = CmbAcao.Text
                     CmbAcao.Visible = False
                    .Col = 1: .SetFocus
                End With
         End If
End Sub

Private Sub ComboCliente_KeyPress(KeyAscii As Integer)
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
        
        S_CenterFormsSon HBSLoc, Me, 800
        S_BackColor Me
        Me.Top = 60
        Show
        STitle
        SCombos
        WhereIm = False
        actDateBegin.Text = Date
        actDateEndBegin.Text = Date
        ActDataAgendada.Text = Date + 1
        actDateBegin.SetFocus
            
errGoForm_Load:
        S_EndOFMessage
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 0: SToExit
               Case 1: FiltrarLctos
               Case 2: DesfazerFiltro
        End Select
End Sub


Private Sub MSHFlexGrid_Click()
        S_ToMarkActiveCell MSHFlexGrid.Col, MSHFlexGrid.Row, MSHFlexGrid
        With MSHFlexGrid
                 Select Case .Col
                          Case 8
                               'If CmbAcao.ListIndex > 1 Then
                                    CmbAcao.Visible = True
                                    CmbAcao.Top = .Top + (.CellTop - 10)
                                    CmbAcao.Left = .Left + (.CellLeft - 30)
                                    'CmbAcao.Height = (.CellHeight)
                                    CmbAcao.Width = .CellWidth
                                    CmbAcao.SetFocus
                               'End If
                 End Select
          End With
End Sub
