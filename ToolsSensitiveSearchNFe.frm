VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ToolsSensitiveSearchNFe 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pesquisa de Notas Fiscais"
   ClientHeight    =   8550
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14475
   Icon            =   "ToolsSensitiveSearchNFe.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8550
   ScaleWidth      =   14475
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameConsulta 
      Height          =   8535
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14415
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
         Height          =   1935
         Left            =   2040
         TabIndex        =   2
         Top             =   240
         Width           =   12255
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
            Height          =   1575
            Left            =   120
            TabIndex        =   8
            Top             =   240
            Width           =   3735
            Begin rdActiveDate.ActiveDate actDateBegin 
               Height          =   315
               Left            =   2160
               TabIndex        =   9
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
            Begin rdActiveDate.ActiveDate actDateEndBegin 
               Height          =   315
               Left            =   2160
               TabIndex        =   10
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
               TabIndex        =   12
               Top             =   840
               Width           =   1815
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
               TabIndex        =   11
               Top             =   360
               Width           =   1935
            End
         End
         Begin VB.TextBox txtDescricao 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   4080
            MaxLength       =   100
            TabIndex        =   3
            ToolTipText     =   "Informe o que procura..."
            Top             =   480
            Width           =   5895
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   1
            Left            =   10320
            TabIndex        =   4
            ToolTipText     =   "Pesquisar Clientes "
            Top             =   240
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   1085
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
            Picture         =   "ToolsSensitiveSearchNFe.frx":0C9A
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   2
            Left            =   10320
            TabIndex        =   5
            ToolTipText     =   "Retirar Filtro"
            Top             =   960
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   1085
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
            Picture         =   "ToolsSensitiveSearchNFe.frx":0EA3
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
            Left            =   4080
            TabIndex        =   6
            Top             =   240
            Width           =   1335
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridConsultas 
         Height          =   5175
         Left            =   120
         TabIndex        =   1
         Top             =   2280
         Width           =   14175
         _ExtentX        =   25003
         _ExtentY        =   9128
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   0
         Left            =   12480
         TabIndex        =   7
         ToolTipText     =   "Sair da consulta"
         Top             =   7560
         Width           =   1695
         _ExtentX        =   2990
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
         Picture         =   "ToolsSensitiveSearchNFe.frx":108C
         BackColor       =   14215660
      End
      Begin VB.Image Image2 
         Height          =   1815
         Left            =   120
         Picture         =   "ToolsSensitiveSearchNFe.frx":1283
         Top             =   360
         Width           =   1815
      End
   End
End
Attribute VB_Name = "ToolsSensitiveSearchNFe"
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
Dim Consulta As String
Dim Parametro As String
Dim rstPesquisarEventos As New ADODB.Recordset
Dim cmdPesquisarEventos As New ADODB.Command
Private myWhoParameters As Variant
Private myWhoForm As Variant
Private myWhoField As Variant
Private myWhoRelationShip As Variant
Private myWhoSql As Variant

Public Property Let PassVarWhoParameters(ByVal vNewValue As Variant)
         myWhoParameters = vNewValue
End Property

Public Property Let PassVarWhoForm(ByVal vNewValue As Variant)
         myWhoForm = vNewValue
End Property

Public Property Let PassVarWhoField(ByVal vNewValue As Variant)
         myWhoField = vNewValue
End Property

Public Property Let PassVarWhoRelationShip(ByVal vNewValue As Variant)
         myWhoRelationShip = vNewValue
End Property

Public Property Let PassVarWhoSql(ByVal vNewValue As Variant)
         myWhoSql = vNewValue
End Property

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
            
          Consulta = "SP_ReturnConsultaNFeTodas"
         Parametro = ""
          If txtDescricao <> vbNullString Then
                  Consulta = "SP_ReturnConsultaNFePorCliente"
                  Parametro = "%" & txtDescricao.Text & "%"
          End If
          If actDateBegin.Text <> vbNullString And actDateEndBegin.Text <> vbNullString Then
                 Consulta = "SP_ReturnConsultaNFePorData"
                 Parametro = actDateBegin.Text & "," & actDateEndBegin.Text
                 Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                     cmdPesquisarEventos.CommandText = Consulta
                 Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(actDateBegin.Text, actDateEndBegin.Text), adCmdStoredProc)
          Else
                 Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                     cmdPesquisarEventos.CommandText = Consulta
                 Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Parametro, adCmdStoredProc)
          End If
          With rstPesquisarEventos
               STitle
               If .RecordCount > 0 Then
                  Do While Not .EOF
                                       
                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_NotaFiscal
                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = IIf(IsNull(!NotaFiscal), vbNullString, !NotaFiscal)
                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!serie), vbNullString, !serie)
                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!TipoOperacao), vbNullString, !TipoOperacao)
                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!DataEmissao), vbNullString, !DataEmissao)
                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!DataAutorizacao), vbNullString, !DataAutorizacao)
                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!Nome), vbNullString, !Nome)
                            If !FlagCancelada Then
                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = "CANCELADA"
                            Else
                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = IIf(IsNull(!status), vbNullString, !status)
                            End If
                            MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 8) = IIf(IsNull(!TotalDaNota), 0, Format(!TotalDaNota, cMaskCurrency))
                            S_FlexGridColor MSHFlexGridConsultas
                            MSHFlexGridConsultas.AddItem vbNullString
                            .MoveNext
                   Loop
                End If
                rstPesquisarEventos.Close
                Set rstPesquisarEventos = Nothing
           End With
           SCorNotasCanceladas
           
ErrFiltrar:
           S_EndOFMessage
End Sub
Private Sub SCorNotasCanceladas()
        Dim Coluna As Integer
        Dim i As Integer
        Dim CountForItens As Integer
        Dim CountForColors As Integer
        With MSHFlexGridConsultas
              For CountForItens = 1 To .Rows - 1
                  If .TextMatrix(CountForItens, 7) = "CANCELADA" Then
                        For CountForColors = 1 To .Cols - 1
                            .Row = CountForItens
                            .Col = CountForColors
                            .CellForeColor = vbRed
                        Next
                  End If
              Next
        End With
End Sub
Private Sub DesfazerFiltro()
          Dim Controles As Control
          For Each Controles In Me.Controls
              If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
          Next
          STitle
          txtDescricao.SetFocus
          Exit Sub
        
trata_erro:
        MsgBox Err.Description
ErrorImport:
       S_EndOFMessage
End Sub

Private Sub STitle()
        With MSHFlexGridConsultas
              .Clear: .Rows = 2: .Cols = 9: .Row = 0
              .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
              .Col = 1: .Text = "Nota": .ColWidth(1) = 1020: .ColAlignment(1) = flexAlignLeftCenter
              .Col = 2: .Text = "Serie": .ColWidth(2) = 600: .ColAlignment(2) = flexAlignLeftCenter
              .Col = 3: .Text = "Tipo Operação": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignLeftCenter
              .Col = 4: .Text = "Data Emissão": .ColWidth(4) = 1300: .ColAlignment(4) = flexAlignLeftCenter
              .Col = 5: .Text = "Data Autorização": .ColWidth(5) = 1600: .ColAlignment(5) = flexAlignLeftCenter
              .Col = 6: .Text = "Cliente": .ColWidth(6) = 4870: .ColAlignment(6) = flexAlignLeftCenter
              .Col = 7: .Text = "Status": .ColWidth(7) = 2000: .ColAlignment(7) = flexAlignLeftCenter
              .Col = 8: .Text = "Valor": .ColWidth(8) = 1200: .ColAlignment(8) = flexAlignRightCenter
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
        If IniToShowDatesAutomatic Then actDateBegin.Text = Date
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
        If IniToShowDatesAutomatic Then actDateEndBegin.Text = Date
        actDateEndBegin.SelLength = Len(actDateEndBegin.Text)
        actDateEndBegin.BackColor = IniColorGoFocus
End Sub

Private Sub actDateEndBegin_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then FiltrarLctos
End Sub

Private Sub actDateEndBegin_LostFocus()
        actDateEndBegin.BackColor = IniColorLostFocus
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
                  WhereIm = False
                  actDateBegin.Text = "01" & Right(Date, 8)
                  actDateEndBegin.Text = Date
                  txtDescricao.SetFocus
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


Private Sub MSHFlexGridConsultas_DblClick()
        If MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0) <> vbNullString Then
                 FaturamentoNfe.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                 SToExit
        End If
End Sub

Private Sub MSHFlexGridConsultas_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
        If MSHFlexGridConsultas.MouseRow <> 0 Then Exit Sub
        SortByColumn MSHFlexGridConsultas.MouseCol
End Sub

Private Sub txtDescricao_Change()
          
          FiltrarLctos
End Sub

Private Sub txtDescricao_GotFocus()
        With txtDescricao
                .SelLength = Len(.Text)
                .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then FiltrarLctos
End Sub

Private Sub txtDescricao_LostFocus()
         txtDescricao.BackColor = IniColorLostFocus
End Sub

