VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form TabelasGenericas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Tabela Generica"
   ClientHeight    =   8070
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11250
   Icon            =   "Tabela_Genericas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   8070
   ScaleWidth      =   11250
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   9840
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   11
      Top             =   1080
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   14
         ToolTipText     =   "Relatórios"
         Top             =   5400
         Visible         =   0   'False
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Imprimir   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tabela_Genericas.frx":0C9A
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   12
         ToolTipText     =   "Ir para o próximo registro."
         Top             =   600
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tabela_Genericas.frx":0E97
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   13
         ToolTipText     =   "Ir para o último registro."
         Top             =   0
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tabela_Genericas.frx":106F
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   15
         ToolTipText     =   "Pesquisa"
         Top             =   5160
         Visible         =   0   'False
         Width           =   1335
         _ExtentX        =   2355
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
         Picture         =   "Tabela_Genericas.frx":1278
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   16
         ToolTipText     =   "Exclusão do Fornecedor."
         Top             =   1200
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Excluir      "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tabela_Genericas.frx":1481
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   17
         ToolTipText     =   "Gravar ou Alterar um Fornecedor."
         Top             =   1920
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Gravar     "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tabela_Genericas.frx":1668
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   18
         ToolTipText     =   "Incluir um novo Cliente."
         Top             =   2640
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Novo       "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tabela_Genericas.frx":17F3
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   19
         ToolTipText     =   "Ir para o primeiro registro."
         Top             =   0
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tabela_Genericas.frx":198D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   20
         ToolTipText     =   "Voltar para o registro anterior."
         Top             =   600
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tabela_Genericas.frx":1B99
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   21
         ToolTipText     =   "Sair do cadastro de Fornecedores"
         Top             =   3360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Sair          "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tabela_Genericas.frx":1D73
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin VB.PictureBox piclogo 
      Height          =   375
      Left            =   120
      Picture         =   "Tabela_Genericas.frx":1F67
      ScaleHeight     =   315
      ScaleWidth      =   675
      TabIndex        =   9
      Top             =   840
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Frame FrameBloqueio 
      Height          =   6375
      Index           =   0
      Left            =   60
      TabIndex        =   3
      Top             =   960
      Width           =   9735
      Begin VB.TextBox txtDescricao 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1440
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   0
         ToolTipText     =   "Informe a descrição mais completa, detalhada da Classificação oFiscal. (Tamanho 50 Posições)"
         Top             =   600
         Width           =   8175
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   0
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   7
         Top             =   1800
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox txtAutomatico 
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
         Left            =   360
         MaxLength       =   20
         TabIndex        =   6
         Top             =   1320
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F0F0F0&
         Height          =   300
         Left            =   1440
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   2
         ToolTipText     =   "Informe o código da Classificação Fiscal."
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtIDGenerica 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   40
         TabIndex        =   4
         Top             =   960
         Visible         =   0   'False
         Width           =   1095
      End
      Begin MSComctlLib.ListView ListViewGenerica 
         Height          =   5295
         Left            =   1440
         TabIndex        =   1
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   960
         Width           =   8175
         _ExtentX        =   14420
         _ExtentY        =   9340
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   0
         BackColor       =   16777215
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   2
         Left            =   105
         TabIndex        =   8
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   630
         Width           =   1140
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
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
         Index           =   0
         Left            =   540
         TabIndex        =   5
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   270
         Width           =   705
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   11250
      _ExtentX        =   19844
      _ExtentY        =   1614
      BackColor       =   14737632
      BorderStyle     =   1
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontDescription {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColorDescription=   4210752
      Picture         =   "Tabela_Genericas.frx":227B1
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   9240
      TabIndex        =   22
      Top             =   7560
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   873
      Caption         =   "Reg.:"
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Tabela_Genericas.frx":227CD
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   0
      Picture         =   "Tabela_Genericas.frx":229B6
      Top             =   7680
      Width           =   5700
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   11280
      X2              =   -480
      Y1              =   7440
      Y2              =   7440
   End
End
Attribute VB_Name = "TabelasGenericas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstGenerica As New ADODB.Recordset
Dim pRecordCountActual
Dim LiGenericaID As ListItem
Dim CountControl As Integer
Dim Tabela As String
Dim CampoID As String
Dim TabelaListView As String
Private myWhoTable As Variant
Private myWhoSex As Boolean

Public Property Let PassVarWhoTable(ByVal vNewValue As Variant)
       myWhoTable = vNewValue
End Property

Public Property Let PassVarWhoSex(ByVal vNewValue As Variant)
       myWhoSex = vNewValue
End Property

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstGenerica
               .Requery
                If .RecordCount > 0 Then
                    Select Case IniRegisterPositioning
                           Case Is = 0
                                If .RecordCount > 0 Then .MoveLast: .MoveFirst
                                SToLoad
                           Case Is = 1
                                If .RecordCount > 0 Then .MoveFirst: .MoveLast
                                SToLoad
                           Case Is = 2
                                SToNew
                    End Select
                Else
                    SToNew
                End If
         End With
End Sub

Private Sub SToReport()
        Select Case myWhoTable
               Case "SituacaoObra"
                    S_Reports "rptVendasTabelaSituacaoObra.rpt", "Vendas_TabelaSituacaoObras", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Bloqueios"
                    S_Reports "rptVendasTabelaBloqueio.rpt", "Vendas_TabelaBloqueio", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Regime Tributario"
                    S_Reports "rptVendasTabelaRegimeTributario.rpt", "Vendas_TabelaRegimeTributario", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Situacao Cliente"
                    S_Reports "rptVendasTabelaSituacaoCliente.rpt", "Vendas_TabelaSituacaoCliente", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Situacao Orcamento"
                    S_Reports "rptVendasTabelaSituacaoOrcamento.rpt", "Vendas_TabelaSituacaoOrcamento", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Tipo de Frete"
                    S_Reports "rptVendasTabelaTipoDeFrete.rpt", "Vendas_TabelaTipoDeFrete", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Tipo de ICMS"
                    S_Reports "rptVendasTabelaTipoDeICMS.rpt", "Vendas_TabelaTipoDeICMS", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Tipo de IPI"
                    S_Reports "rptVendasTabelaTipoDeIPI.rpt", "Vendas_TabelaTipoDeIPI", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Tipo de Transporte"
                    S_Reports "rptVendasTabelaTipoDeTransporte.rpt", "Vendas_TabelaTipoDeTransporte", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Condicoes de Pagamento"
                    S_Reports "rptFaturamentoCondicoesDePagamento.rpt", "Faturamento_TabelaCondicoesDePagamento", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Linha de Produto"
                    S_Reports "rptVendasTabelaLinhaDeProduto.rpt", "Vendas_TabelaLinhaDoProduto", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
              Case "Forma de Pagamento"
                    S_Reports "rptFaturamentoFormaPagamento.rpt", "Faturamento_TabelaFormaDePagamento", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
              Case "Marcas"
                    S_Reports "rptTabelaMarcas.rpt", "SystemTabela_Marca", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
              Case "Depositos"
                    S_Reports "rptTabelaDepositos.rpt", "Tabela_Depositos", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
              Case "Linha Produtos"
                    S_Reports "rptLinhaProdutos.rpt", "Vendas_TabelaLinhaDoProduto", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
        End Select

        S_EndOFMessage
End Sub

Private Sub SViewGenerica()
        Let SqlView = CampoID & "=" & Trim(Mid((ListViewGenerica.SelectedItem.Key), 4, Len(ListViewGenerica.SelectedItem.Key) - 3))
        With rstGenerica
             If .RecordCount > 0 Then .MoveFirst
             .Find SqlView
             If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SListViewGenerica()
        S_Message "Carregando Consulta..."
                  Dim rstListViewGenerica As New ADODB.Recordset
                  Dim SqlViewListViewGenerica As String
                  
                  Let SqlViewListViewGenerica = "SPVendas_ListViewTabelaBloqueio"
                  Set rstListViewGenerica = CreateObject("ADODB.RecordSet")
                  Set rstListViewGenerica.ActiveConnection = CnnConexao
                  rstListViewGenerica.Open SqlView, , adOpenKeyset, adCmdTable
                  
        S_Message "Cria o cabecalho..."
                    With ListViewGenerica
                         .ColumnHeaders.Clear
                         .ListItems.Clear
                         .ColumnHeaders.Add , , "ID", 0
                         .ColumnHeaders.Add , , "Código", 800, lvwColumnLeft
                         .ColumnHeaders.Add , , "Descrição", 5600, lvwColumnLeft
                     End With
                     
        S_Message "Carga de registro..."
                  With rstListViewGenerica
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiGenericaID = ListViewGenerica.ListItems.Add(, "ID" & Str(.Fields(0)), .Fields(0))
                                   LiGenericaID.SubItems(1) = F_Zero(CStr(IIf(IsNull(.Fields(0)), 0, .Fields(0))), 4)
                                   LiGenericaID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                   
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewGenerica.Close
        Set rstListViewGenerica = Nothing
        S_ListViewColor Me, ListViewGenerica, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstGenerica, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstGenerica, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstGenerica, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstGenerica, MOVE_LAST, Me) Then SToLoad
End Sub


Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToExclude
        End If

        If Trim(txtIDGenerica.Text) = vbNullString Then
           S_ErroBox "Sem " & myWhoTable & " ativo...", "Para poder excluir é necessário que o(a) " & myWhoTable & " esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If
                    
        If MsgBox("Deseja realmente Excluir ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
                    
        S_Message "Excluindo registro..."
                  If F_ExcludeRegister(Tabela, txtIDGenerica.Text, Mid(CampoID, 4, Len(CampoID) - 3)) Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                     rstGenerica.Requery
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewGenerica
                    
GoSToExcluse:
        S_EndOFMessage
        Exit Sub

errGoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SToSave()
        
        On Error GoTo GoSToSave
        S_Message "Consistindo dados para gravação..."
         If Not FGenerica("Descricao") Then Exit Sub
                    
         With rstGenerica
                If Trim(txtIDGenerica.Text) = vbNullString Then
                    .AddNew
                Else
                    .Find CampoID & "=" & txtIDGenerica.Text, , adSearchBackward
                    If Not rstGenerica.EOF Then
                       If MsgBox("Registro já existe. Deseja alterar?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                    Else
                        .AddNew
                    End If
                 End If
                 !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                 If IsNull(!DataCadastro) Then !DataCadastro = Date
                 .Update
                 MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                 SToNew
        End With
                   
        SListViewGenerica
        
        S_LockButton Me, False
        
GoSToSave:
        S_EndOFMessage
End Sub

Private Sub SToNew()
        Dim Controles As Control
        
        On Error GoTo errGoSToNew
        
        S_Message "Limpando campos para novas entradas..."
        For Each Controles In Me.Controls
             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        txtDescricao.SetFocus
        
        S_LockButton Me, False
        Let pRecordCountActual = rstGenerica.RecordCount
        S_ShotCutKeyBaseboard rstGenerica.AbsolutePosition, rstGenerica.RecordCount, Me
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
        
        On Error GoTo errGoSToLoad
        SToNew
        
        With rstGenerica
               If .BOF Then GoTo errGoSToLoad
               If .EOF Then GoTo errGoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
                          txtIDGenerica.Text = .Fields(0)
                          txtCodigo.Text = F_Zero(CStr(.Fields(0)), 4)
                          txtDescricao.Text = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                          If IsNull(!DataCadastro) Then !DataCadastro = Date
                               
                          S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With
        
errGoSToLoad:
        S_EndOFMessage
End Sub

Private Function FGenerica(Aba As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "Descricao"
                    If Trim(txtDescricao.Text) = vbNullString Then
                       S_ErroBox "A Linha de Produto não foi preenchida...", _
                                 "Informe o código da Linha de Produto que deseja.", _
                                 "Validação de Campo - Descrição."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case Aba
                  Case "Descricao": txtDescricao.SetFocus
           End Select
        End If
        
        FGenerica = Flag
        S_EndOFMessage
End Function

Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = McroundbuttonRodape.ToolTipText
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
           Select Case KeyCode
                  Case vbKeyF4: SToReport
                  Case vbKeyF6: SToExclude
                  Case vbKeyF7: SToSave
                  Case vbKeyF8: SToNew
                  Case vbKeyHome: If Shift = 1 Then SToNextRegister
                  Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
                  Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
                  Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
                  Case vbKeyEscape: SToExit
           End Select
End Sub

Private Sub Form_Load()
       
        On Error GoTo errGoForm_Load
        
        S_Message "Definindo Tabela a trabalhar..."
                  Select Case myWhoTable
                         Case "Tipo Cliente"
                              Let Tabela = "Tabela_TipoCliente"
                              Let NomeCaption = "Tabela Tipo de Cliente"
                              Let CampoID = "ID_TipoCliente"
                              Let TabelaListView = "Pesquisa_TipoCliente"
                         Case "Tipo Documento"
                              Let Tabela = "Tabela_TipoDocumento"
                              Let NomeCaption = "Tabela Tipo de Documento"
                              Let CampoID = "ID_TipoDocumento"
                              Let TabelaListView = "Pesquisa_TipoDocumento"
                         Case "FormaPagamentoFinanceiro"
                              Let Tabela = "Tabela_FormaPagamentoFinanceiro"
                              Let NomeCaption = "Tabela Forma de Pagamento"
                              Let CampoID = "ID_FormaPagamento"
                              Let TabelaListView = "Pesquisa_FormaPagamentoFinanceiro"
                         Case "SituacaoObra"
                              Let Tabela = "Vendas_TabelaSituacaoObras"
                              Let NomeCaption = "Tabela Situação da Obras"
                              Let CampoID = "ID_SituacaoObra"
                              Let TabelaListView = "SPVendas_ListViewTabelaSituacaoObras"
                         Case "Bloqueios"
                              Let Tabela = "Vendas_TabelaBloqueio"
                              Let NomeCaption = "Tabela de Bloqueios"
                              Let CampoID = "ID_Bloqueio"
                              Let TabelaListView = "SPVendas_ListViewTabelaBloqueio"
                         Case "Regime Tributario"
                              Let Tabela = "Vendas_TabelaRegimeTributario"
                              Let NomeCaption = "Tabela de Regime Tributário"
                              Let CampoID = "ID_RegimeTributario"
                              Let TabelaListView = "SPVendas_ListViewTabelaRegimeTributario"
                         Case "Situacao Cliente"
                              Let Tabela = "Vendas_TabelaSituacaoCliente"
                              Let NomeCaption = "Tabela de Situacao do Cliente"
                              Let CampoID = "ID_SituacaoCliente"
                              Let TabelaListView = "SPVendas_ListViewTabelaSituacaoCliente"
                         Case "Situacao Orcamento"
                              Let Tabela = "Vendas_TabelaSituacaoOrcamento"
                              Let NomeCaption = "Tabela de Situação do Orçamento"
                              Let CampoID = "ID_SituacaoOrcamento"
                              Let TabelaListView = "SPVendas_ListViewTabelaSituacaoOrcamento"
                         Case "Tipo de Frete"
                              Let Tabela = "Vendas_TabelaTipoDeFrete"
                              Let NomeCaption = "Tabela de Tipo de Frete"
                              Let CampoID = "ID_TipoDeFrete"
                              Let TabelaListView = "SPVendas_ListViewTabelaTipoDeFrete"
                         Case "Tipo de ICMS"
                              Let Tabela = "Vendas_TabelaTipoDeICMS"
                              Let NomeCaption = "Tabela de Tipo de ICMS"
                              Let CampoID = "ID_TipoDeICMS"
                              Let TabelaListView = "SPVendas_ListViewTabelaTipoDeICMS"
                         Case "Tipo de IPI"
                              Let Tabela = "Vendas_TabelaTipoDeIPI"
                              Let NomeCaption = "Tabela de Tipo de IPI"
                              Let CampoID = "ID_TipoDeIPI"
                              Let TabelaListView = "SPVendas_ListViewTabelaTipoDeIPI"
                         Case "Tipo de Transporte"
                              Let Tabela = "Vendas_TabelaTipoDeTransporte"
                              Let NomeCaption = "Tabela de Tipo de Transporte"
                              Let CampoID = "ID_TipoDeTransporte"
                              Let TabelaListView = "SPVendas_ListViewTabelaTipoDeTransporte"
                         Case "Condicoes de Pagamento"
                              Let Tabela = "Faturamento_TabelaCondicoesDePagamento"
                              Let NomeCaption = "Tabela de Condições de Pagamento"
                              Let CampoID = "ID_CondicaoDePagamento"
                              Let TabelaListView = "SPFaturamento_ListViewTabelaCondicaoDePagamento"
                         Case "Linha de Produto"
                              Let Tabela = "Vendas_TabelaLinhaDoProduto"
                              Let NomeCaption = "Tabela Linha de Produto"
                              Let CampoID = "ID_LinhaDoProduto"
                              Let TabelaListView = "SPVendas_ListViewTabelaLinhaDoProduto"
                         Case "Forma de Pagamento"
                              Let Tabela = "Faturamento_TabelaFormaDePagamento"
                              Let NomeCaption = "Tabela Forma de Pagamento"
                              Let CampoID = "ID_FormaDePagamento"
                              Let TabelaListView = "SPFaturamento_ListViewTabelaFormaDePagamento"
                          Case "Marcas"
                              Let Tabela = "SystemTabela_Marca"
                              Let NomeCaption = "Tabela de Marcas"
                              Let CampoID = "ID_Marca"
                              Let TabelaListView = "Pesquisa_Marcas"
                              
                          Case "Tipo de Produto"
                              Let Tabela = "SystemTabelaCbo_TipoDeProduto"
                              Let NomeCaption = "Tabela Tipo de Produto"
                              Let CampoID = "ID_TipoDeProduto"
                              Let TabelaListView = "SystemTabelaCbo_TipoDeProduto"
                          Case "Motivos"
                              Let Tabela = "Tabela_Motivo"
                              Let NomeCaption = "Tabela Motivos - Telemarketing"
                              Let CampoID = "ID_Motivo"
                              Let TabelaListView = "Pesquisa_Motivo"
                        Case "Depositos"
                              Let Tabela = "Tabela_Depositos"
                              Let NomeCaption = "Tabela Depositos"
                              Let CampoID = "ID_Deposito"
                              Let TabelaListView = "Pesquisa_Deposito"
                        Case "Linha Produtos"
                              Let Tabela = "Vendas_TabelaLinhaDoProduto"
                              Let NomeCaption = "Linha de Produtos"
                              Let CampoID = "ID_LinhaDoProduto"
                              Let TabelaListView = "SPVendas_CboTabelaLinhaDoProduto"
                  End Select
                  
        S_Message "Janela da Tabela - " & myWhoTable
                  Let VersaoWin = "V1.0.0.3 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, NomeCaption, NomeCaption, myWhoSex, True
                  txtCodigo.BackColor = RGB(192, 223, 239)
                  Me.Top = 100
                  Show
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables(Tabela) Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlView = "Select * From " & Tabela & " Where " & Tabela & ".FlagExclusao=False"
                                            
        S_Message "Abrindo banco de dados..."
                  Set rstGenerica = CreateObject("ADODB.RecordSet")
                  Set rstGenerica.ActiveConnection = CnnConexao
                      rstGenerica.Open SqlView, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  Let CountControl = 1
                  S_ShotCutKeyBaseboard rstGenerica.AbsolutePosition, rstGenerica.RecordCount, Me
                  Let pRecordCountActual = rstGenerica.RecordCount
                  SListViewGenerica
        
        S_Message "Posicionamento de registro..."
                  SPosicionamento
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstGenerica.Close
        Set rstGenerica = Nothing
End Sub

Private Sub ListViewGenerica_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewGenerica, ColumnHeader.Index - 1
End Sub

Private Sub ListViewGenerica_DblClick()
        SViewGenerica
End Sub

Private Sub ListViewGenerica_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SViewGenerica
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave
               Case 6: SToExclude
               Case 4: SToReport
               Case 3: SToLastRegister
               Case 2: SToNextRegister
               Case 1: SToPreviousRegister
               Case 0: SToFirstRegister
        End Select
End Sub

Private Sub mcroundbuttonMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = mcroundbuttonMenu(Index).ToolTipText
End Sub

Private Sub txtAutomatico_Change()
        If Trim(txtAutomatico.Text) <> vbNullString Then
           With rstGenerica
                If .RecordCount > 0 Then .MoveFirst
                .Find CampoID & "=" & txtAutomatico.Text
                If Not .EOF Then SToLoad
           End With
        End If
        S_EndOFMessage
End Sub

Private Sub txtDescricao_Change()
        Me.Caption = VersaoWin & "  " & txtDescricao.Text
        S_LockButton Me, True
End Sub

Private Sub txtDescricao_GotFocus()
        With txtDescricao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           With rstGenerica
                .Find "Descricao='" & txtDescricao.Text & "'"
                If Not .EOF Then
                   SToLoad
                Else
                   SToSave
                End If
           End With
        End If
End Sub

Private Sub txtDescricao_LostFocus()
        txtDescricao.BackColor = IniColorLostFocus
End Sub
