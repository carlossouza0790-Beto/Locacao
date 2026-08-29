VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ConsultaFaturasEmitidas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Faturas Emitidas"
   ClientHeight    =   8655
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14895
   Icon            =   "Consulta_FaturasEmitidas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8655
   ScaleWidth      =   14895
   Begin VB.Frame FrameConsulta 
      Height          =   8535
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14775
      Begin VB.TextBox txtTotalAReceber 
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
         Left            =   7560
         MaxLength       =   10
         TabIndex        =   18
         Tag             =   "N"
         Top             =   8040
         Width           =   2055
      End
      Begin VB.TextBox txtTotalRecebido 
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
         Left            =   1920
         MaxLength       =   10
         TabIndex        =   16
         Tag             =   "N"
         Top             =   8040
         Width           =   2055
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
         Height          =   2055
         Left            =   2040
         TabIndex        =   2
         Top             =   240
         Width           =   12615
         Begin VB.TextBox txtIDCliente 
            Height          =   285
            Left            =   7680
            TabIndex        =   22
            Top             =   840
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.CommandButton cmdConsultaClientes 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   10200
            Picture         =   "Consulta_FaturasEmitidas.frx":3AFA
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   480
            Width           =   375
         End
         Begin VB.TextBox txtCliente 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3840
            MaxLength       =   100
            TabIndex        =   20
            Top             =   480
            Width           =   6375
         End
         Begin VB.TextBox txtFatura 
            Height          =   375
            Left            =   3840
            TabIndex        =   14
            Tag             =   "Digite o Numero da Fatura"
            Top             =   1080
            Width           =   1695
         End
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
            ToolTipText     =   "Pesquisar"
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
            Picture         =   "Consulta_FaturasEmitidas.frx":57F4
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
            Picture         =   "Consulta_FaturasEmitidas.frx":59FD
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   0
            Left            =   10680
            TabIndex        =   10
            ToolTipText     =   "Sair da Consulta"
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
            Picture         =   "Consulta_FaturasEmitidas.frx":5BE6
            BackColor       =   14215660
         End
         Begin VB.Label Label2 
            Caption         =   "Fatura"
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
            TabIndex        =   15
            Top             =   840
            Width           =   1335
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
            Left            =   3840
            TabIndex        =   11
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
         TabIndex        =   12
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
      Begin VB.Label Label5 
         Caption         =   "A Receber:"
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
         Left            =   5640
         TabIndex        =   19
         Top             =   8040
         Width           =   2655
      End
      Begin VB.Label Label4 
         Caption         =   "Recebido:"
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
         Left            =   240
         TabIndex        =   17
         Top             =   8040
         Width           =   1695
      End
      Begin VB.Image Image2 
         Height          =   1815
         Left            =   120
         Picture         =   "Consulta_FaturasEmitidas.frx":5DDA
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
         TabIndex        =   13
         Top             =   8040
         Width           =   1335
      End
   End
End
Attribute VB_Name = "ConsultaFaturasEmitidas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub SortByColumn(ByVal sort_column As Integer)
   
    MSHFlexGridConsultas.Visible = False
    MSHFlexGridConsultas.Refresh

    ' Classifica usando a coluna clicada.
    MSHFlexGridConsultas.Col = sort_column
    MSHFlexGridConsultas.ColSel = sort_column
    MSHFlexGridConsultas.Row = 0
    MSHFlexGridConsultas.RowSel = 0

    ' Se esta for uma nova coluna de classificação, classifique em ordem crescente.
    ' Caso contrário, altere a ordem de classificação que usamos.
    If m_SortColumn <> sort_column Then
        m_SortOrder = flexSortGenericAscending
    ElseIf m_SortOrder = flexSortGenericAscending Then
        m_SortOrder = flexSortGenericDescending
    Else
     m_SortOrder = flexSortGenericAscending
    End If
    MSHFlexGridConsultas.Sort = m_SortOrder

    ' Restaura o nome da coluna de classificação anterior.
    If m_SortColumn >= 0 Then
        MSHFlexGridConsultas.TextMatrix(0, m_SortColumn) = _
            Mid$(MSHFlexGridConsultas.TextMatrix(0, m_SortColumn), 3)
    End If

    ' Exibe o nome da nova coluna de classificação.
    m_SortColumn = sort_column
    If m_SortOrder = flexSortGenericAscending Then
        MSHFlexGridConsultas.TextMatrix(0, m_SortColumn) = "> " & _
            MSHFlexGridConsultas.TextMatrix(0, m_SortColumn)
    Else
        MSHFlexGridConsultas.TextMatrix(0, m_SortColumn) = "< " & _
            MSHFlexGridConsultas.TextMatrix(0, m_SortColumn)
    End If
    ' Exibe o FlexGrid.
    MSHFlexGridConsultas.Visible = True
End Sub

Private Sub FiltrarLctos()

                        On Error GoTo ErrFiltrar
 
                        Dim Consulta As String
                        Dim Parametro As String
                        Dim rstPesquisarEventos As New ADODB.Recordset
                        Dim cmdPesquisarEventos As New ADODB.Command
                       
                        If txtIDCliente.Text <> "" Then
                             SqlView = "SP_ReturnConsultaFaturasPorCliente"
                        Else
                             SqlView = "SP_ReturnConsultaFaturasPorEmissao"
                        End If
                        If txtFatura.Text <> "" Then Consulta = "SP_ReturnConsultaFaturas"
                        
                        If txtIDCliente.Text <> "" Then
                                Parametro = txtIDCliente.Text
                        Else
                                Parametro = actDateBegin.Text
                        End If
                        If Parametro = "" Then
                           MsgBox "Nenhum parametro definido. Escolha um campo para efetuar a pesquisa", vbExclamation, "Consistencia de Pesquisa"
                           Exit Sub
                        End If
                        
                        Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                            cmdPesquisarEventos.CommandText = SqlView
                        If txtIDCliente.Text <> "" Then
                             Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(txtIDCliente.Text, actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                        Else
                              Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
                        End If
                        If txtFatura.Text <> "" Then
                              Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, txtFatura.Text, adCmdStoredProc)
                        End If
                        
                        With rstPesquisarEventos
                             STitle
                             txtTotal.Text = 0
                             txtTotalAReceber.Text = 0
                             txtTotalRecebido.Text = 0
                             If .RecordCount > 0 Then
                                Do While Not .EOF
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Financas
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!Documento), vbNullString, !Documento)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!DataFatura), vbNullString, !DataFatura)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Valor), Format(!Valor, cMaskCurrency), Format(!Valor, cMaskCurrency))
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!FormaPagamento), vbNullString, !FormaPagamento)
                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = IIf(!FlagStatus, "RECEBIDO", "A RECEBER")
                                        
                                        MSHFlexGridConsultas.AddItem vbNullString
                                        txtTotal.Text = txtTotal.Text + !Valor
                                        If !FlagStatus Then
                                            txtTotalRecebido.Text = txtTotalRecebido.Text + !Valor
                                        Else
                                            txtTotalAReceber.Text = txtTotalAReceber.Text + !Valor
                                        End If
                                        
                                        .MoveNext
                                Loop
                             End If
                        End With
                        txtTotal.Text = Format(txtTotal.Text, cMaskCurrency)
                        txtTotalAReceber.Text = Format(txtTotalAReceber.Text, cMaskCurrency)
                        txtTotalRecebido.Text = Format(txtTotalRecebido.Text, cMaskCurrency)
                        SCorStatus
ErrFiltrar:
         S_EndOFMessage
End Sub
Private Sub DesfazerFiltro()
          Dim Controles As Control
          For Each Controles In Me.Controls
              If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
          Next
          STitle
          actDateBegin.SetFocus
ErrorImport:
       S_EndOFMessage
End Sub

Private Sub STitle()
        With MSHFlexGridConsultas
            .Clear: .Rows = 2: .Cols = 9: .Row = 0
            .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
            .Col = 1: .Text = "Fatura": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignLeftCenter
            .Col = 2: .Text = "Cliente": .ColWidth(2) = 5680: .ColAlignment(2) = flexAlignLeftCenter
            .Col = 3: .Text = "Data": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignCenterCenter
            .Col = 4: .Text = "Vencimento": .ColWidth(4) = 1500: .ColAlignment(4) = flexAlignCenterCenter
            .Col = 5: .Text = "Valor": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignRightCenter
            .Col = 6: .Text = "Forma Pagto.": .ColWidth(6) = 1500: .ColAlignment(6) = flexAlignLeftCenter
            .Col = 7: .Text = "Status": .ColWidth(7) = 1540: .ColAlignment(7) = flexAlignCenterCenter
            .Col = 8: .Text = "ID_FaturaUnificada": .ColWidth(8) = 0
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
        If KeyAscii = vbKeyReturn Then txtCliente.SetFocus
End Sub

Private Sub actDateEndBegin_LostFocus()
        actDateEndBegin.BackColor = IniColorLostFocus
End Sub
Private Sub ComboCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
End Sub

Private Sub cmdConsultaClientes_Click()
        With ToolsSensitiveSearchCadastros
                .PassVarWhoForm = Me.Name
                .PassVarWhoField = "Cliente"
                .Show
        End With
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
        If MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0) <> vbNullString Then SConsultarFatura
End Sub

Private Sub SConsultarFatura()

        On Error GoTo ErrorConsultaFatura
        Dim rstOrcamento As New ADODB.Recordset
        Dim CountGrid As Integer
        Dim CountTable As Long
        Dim sqlUltimaFatura As String
        Dim FlagDescricaoUnica As Boolean
        Let SqlView = "Select * From Vendas_Orcamentos " & _
                                     "Where Vendas_Orcamentos.FlagExclusao=False and Vendas_Orcamentos.ID_Empresa=" & EmpresaID & _
                                     " order by ID_Orcamento"

        Set rstOrcamento = CreateObject("ADODB.RecordSet")
        Set rstOrcamento.ActiveConnection = CnnConexao
            rstOrcamento.Open SqlView, , adOpenKeyset, adCmdTable
        
        If MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 7) = True Then
                    Dim rstFaturaDescricaoUnica As New ADODB.Recordset
                    Dim cmdFaturaDescricaoUnica As New ADODB.Command

                    Let sqlUltimaFatura = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                           "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"

                     Set rstFaturaDescricaoUnica = CreateObject("ADODB.RecordSet")
                     Set rstFaturaDescricaoUnica.ActiveConnection = CnnConexao
                         rstFaturaDescricaoUnica.Open sqlUltimaFatura, , adOpenKeyset, adCmdTable
                     With rstFaturaDescricaoUnica
                              If .RecordCount > 0 Then
                                 .MoveLast: .MoveFirst
                                 If !FlagDescricaoUnicaFatura Then
                                     FlagDescricaoUnica = True
                                 Else
                                     FlagDescricaoUnica = False
                                 End If
                              End If
                     End With


                    Dim sqlFaturasUnificadas As String
                    Dim rstFaturasUnificadas As New ADODB.Recordset

                    Let sqlFaturasUnificadas = "Select * From Vendas_OrcamentosFaturasUnificadas " & _
                                      "Where (((Vendas_OrcamentosFaturasUnificadas.FlagExclusao)=False) and ((Vendas_OrcamentosFaturasUnificadas.ID_Empresa)=" & EmpresaID & ")) " & _
                                      "order by ID_OrcamentoFaturaUnificada"


                    Set rstFaturasUnificadas = CreateObject("ADODB.RecordSet")
                    Set rstFaturasUnificadas.ActiveConnection = CnnConexao
                    rstFaturasUnificadas.Open sqlFaturasUnificadas, , adOpenKeyset, adCmdTable

                     rstFaturasUnificadas.Find "ID_OrcamentoFaturaUnificada = " & MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                     If Not rstOrcamento.EOF Then

                                    S_Message "Carregando View do Relatório..."
                                     If FlagDescricaoUnica Then
                                          Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaUnificadaDescricaoUnica.rpt")

                                     Else
                                         Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(rstOrcamento!Situacao = "CANCELADO", "rptFaturaUnificadaCancelada.rpt", "rptFaturaUnificada.rpt"))
                                     End If
                                    Set pCrystalDatabase = pCrystalReport.Database
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview

                                    S_Message "Verificando localização da base de dados..."

                                    If Left(EmpresaNome, 7) <> "CASSIUS" Then
                                        Set pCrystalSubReport = pCrystalReport.OpenSubreport("Contratos")
                                        For Each pCrystalDatabaseTable In pCrystalSubReport.Database.Tables
                                            pCrystalDatabaseTable.Location = IniPathDataBase
                                        Next
                                    End If
                                    For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next

                                    If FlagDescricaoUnica Then
                                            pCrystalReport.RecordSelectionFormula = "{Vendas_OrcamentosFaturasUnificadas.FlagExclusao}=False " & _
                                                                                    " and {Vendas_OrcamentosFaturasUnificadas.ID_OrcamentoFaturaUnificada} = " & MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 8)

                                    Else
                                            pCrystalReport.RecordSelectionFormula = "{Vendas_OrcamentosFaturasUnificadas.FlagExclusao}=False " & _
                                                                        " and {Vendas_OrcamentosFaturasUnificadas.ID_OrcamentoFaturaUnificada} = " & MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 8) & _
                                                                        " and {Vendas_OrcamentosFaturasUnificadasEquipamentos.ID_OrcamentoFaturaUnificada} = " & MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 8)
                                    End If
                                    ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                                    ToolsIimpression.CRViewerRelatorios.ViewReport

                                    Set pCrystalReport = Nothing
                                    Set pCrystalDatabase = Nothing
                                    Set pCrystalDatabaseTables = Nothing
                                    Set pCrystalSubReport = Nothing

                     Else
                          S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
                     End If
        
        
        Else
        
                    'carregar os equipamentos e acessorios num só arquivo
                    
                     CnnConexao.Execute "Delete * from Temp_Relatorio"
                    
                     Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
                     Dim rstTempEquipamentos As New ADODB.Recordset
                     Dim cmdTempEquipamentos As New ADODB.Command
                     
                     Set cmdTempEquipamentos.ActiveConnection = CnnConexao
                         cmdTempEquipamentos.CommandText = "SPVendas_ReturnEquipamentos"
                     Set rstTempEquipamentos = cmdTempEquipamentos.Execute(, Array(MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0), EmpresaID), adCmdStoredProc)
                     With rstTempEquipamentos
                            If .RecordCount > 0 Then
                               .MoveLast: .MoveFirst
                               Do While Not .EOF
                                        If !Codigo <> vbNullString Then
                                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", " & MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0) & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "  " & !PATRIMONIO & "', '" & !UnidadeMedida & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                                        End If
                                        .MoveNext
                               Loop
                            End If
                            .Requery
                            .Close
                            Set rstTempEquipamentos = Nothing
                            Set cmdTempEquipamentos = Nothing
                     End With
            
                     Rem *** CARREGANDO ITENS DE ACESSÓRIOS ***
                     Dim rstTempAcessorios As New ADODB.Recordset
                     Dim cmdTempAcessorios As New ADODB.Command
                     
                     Set cmdTempAcessorios.ActiveConnection = CnnConexao
                         cmdTempAcessorios.CommandText = "SPVendas_ReturnPedidosAcessorios"
                     Set rstTempAcessorios = cmdTempAcessorios.Execute(, Array(MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0), EmpresaID), adCmdStoredProc)
                     With rstTempAcessorios
                          If .RecordCount > 0 Then
                             .MoveLast: .MoveFirst
                             Do While Not .EOF
                                     If !ID_Acessorio <> vbNullString Then
                                            CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade, Unitario, Total) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", " & MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0) & ", '" & !Codigo & "', '" & F_ChangerAccent(!Descricao) & "', '" & !Unidade & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!Valor, ".", ""), ",", ".") & ", " & Replace(Replace(!Total, ".", ""), ",", ".") & ")"
                                     End If
                                     .MoveNext
                             Loop
                          End If
                          .Requery
                          .Close
                          Set rstTempAcessorios = Nothing
                          Set cmdTempAcessorios = Nothing
                     End With
                  
                     S_Message "Ativando Impressão de Fatura..."
                   
                     If rstOrcamento.RecordCount > 0 Then rstOrcamento.MoveFirst
                     rstOrcamento.Find "ID_Orcamento = " & MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                     If Not rstOrcamento.EOF Then
                                    
            
                                    S_Message "Carregando View do Relatório..."
                                     If Not IsNull(rstOrcamento!DescricaoUnicaFatura) Then
                                        If rstOrcamento!FlagTipoFatura Then
                                           Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptFaturaDescricaoUnica.rpt")
                                        Else
                                           Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptReciboFatura.rpt")
                                        End If
                                    Else
                                       If rstOrcamento!FlagTipoFatura = "1" Then
                                             Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & IIf(rstOrcamento!Situacao = "CANCELADO", "rptFaturaCancelada.rpt", "rptFatura.rpt"))
                                       Else
                                           Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptReciboFatura.rpt")
                                       End If
                                    End If
                                    Set pCrystalDatabase = pCrystalReport.Database
                                    Set pCrystalDatabaseTables = pCrystalDatabase.Tables
            
                                    S_Message "Parametros redefinidos pelo sistema..."
                                    S_ImpPreview
            
                                    S_Message "Verificando localização da base de dados..."
                                    For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                                        pCrystalDatabaseTable.Location = IniPathDataBase
                                    Next
            
                                    pCrystalReport.RecordSelectionFormula = "{Vendas_Orcamentos.FlagExclusao}=False " & _
                                                                            " and {Vendas_Orcamentos.ID_Orcamento} = " & MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                                                                           
                                    ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                                    ToolsIimpression.CRViewerRelatorios.ViewReport
                                    Set pCrystalReport = Nothing
                                    Set pCrystalDatabase = Nothing
                                    Set pCrystalDatabaseTables = Nothing
                                    Set pCrystalSubReport = Nothing

                     Else
                          S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
                     End If
        
        End If
ErrorConsultaFatura:
        S_EndOFMessage
End Sub

Private Sub SCorStatus()
         Dim CountFor As Integer
         Dim CountForColors As Integer
         
         With MSHFlexGridConsultas
              For CountFor = 1 To .Rows - 1
                 If .TextMatrix(CountFor, 7) = "RECEBIDO" Then
                          For CountForColors = 1 To .Cols - 1
                              .Row = CountFor
                              .Col = CountForColors
                              '.CellFontBold = True
                              .CellForeColor = vbWhite 'RGB(46, 139, 87)
                              .CellBackColor = RGB(60, 179, 113)  ' RGB(255, 165, 0)
                          Next
                 End If
              Next
         End With
         
         
End Sub

Private Sub MSHFlexGridConsultas_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
        If MSHFlexGridConsultas.MouseRow <> 0 Then Exit Sub
        SortByColumn MSHFlexGridConsultas.MouseCol
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
        KeyAscii = 0
End Sub
