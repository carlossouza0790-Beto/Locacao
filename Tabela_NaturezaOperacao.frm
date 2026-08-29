VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form TabelaNaturezaOperacao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Natureza de Operação"
   ClientHeight    =   8265
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11700
   Icon            =   "Tabela_NaturezaOperacao.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Picture         =   "Tabela_NaturezaOperacao.frx":0C9A
   ScaleHeight     =   8265
   ScaleWidth      =   11700
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   10080
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   11
      Top             =   1080
      Width           =   1335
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
         Picture         =   "Tabela_NaturezaOperacao.frx":0FA4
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
         Picture         =   "Tabela_NaturezaOperacao.frx":117C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   14
         ToolTipText     =   "Relatórios"
         Top             =   1200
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
         Picture         =   "Tabela_NaturezaOperacao.frx":1385
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   15
         ToolTipText     =   "Pesquisa"
         Top             =   1920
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
         Picture         =   "Tabela_NaturezaOperacao.frx":1582
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   16
         ToolTipText     =   "Exclusão do Fornecedor."
         Top             =   2640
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
         Picture         =   "Tabela_NaturezaOperacao.frx":178B
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   17
         ToolTipText     =   "Gravar ou Alterar um Fornecedor."
         Top             =   3360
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
         Picture         =   "Tabela_NaturezaOperacao.frx":1972
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   18
         ToolTipText     =   "Incluir um novo Cliente."
         Top             =   4080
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
         Picture         =   "Tabela_NaturezaOperacao.frx":1AFD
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
         Picture         =   "Tabela_NaturezaOperacao.frx":1C97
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
         Picture         =   "Tabela_NaturezaOperacao.frx":1EA3
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   21
         ToolTipText     =   "Sair do cadastro de Fornecedores"
         Top             =   4800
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
         Picture         =   "Tabela_NaturezaOperacao.frx":207D
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin VB.Frame FrameBloqueio 
      Height          =   6615
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   960
      Width           =   9855
      Begin VB.OptionButton OptGeraFaturamento 
         Caption         =   "Esta Natureza de Operação Gera Faturamento"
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
         Left            =   1560
         TabIndex        =   10
         Top             =   840
         Visible         =   0   'False
         Width           =   4695
      End
      Begin VB.TextBox txtDescricao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1560
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         ToolTipText     =   "Informe a descrição mais completa, detalhada da Classificação oFiscal. (Tamanho 50 Posições)"
         Top             =   480
         Width           =   8175
      End
      Begin VB.TextBox txtCfop 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   240
         MaxLength       =   12
         ScrollBars      =   2  'Vertical
         TabIndex        =   4
         ToolTipText     =   "Informe a descrição mais completa, detalhada da Classificação oFiscal. (Tamanho 50 Posições)"
         Top             =   480
         Width           =   1095
      End
      Begin VB.TextBox txtIDNaturezaOperacao 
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
         TabIndex        =   3
         Top             =   1920
         Visible         =   0   'False
         Width           =   1095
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
         TabIndex        =   2
         Top             =   2280
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   0
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   1
         Top             =   2760
         Visible         =   0   'False
         Width           =   975
      End
      Begin MSComctlLib.ListView ListViewNaturezaOperacao 
         Height          =   5295
         Left            =   120
         TabIndex        =   6
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   1200
         Width           =   9615
         _ExtentX        =   16960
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
         Appearance      =   0
         NumItems        =   0
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "CFOP:"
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
         Index           =   1
         Left            =   240
         TabIndex        =   8
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   240
         Width           =   675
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
         Left            =   1560
         TabIndex        =   7
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   240
         Width           =   1140
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   945
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   11700
      _ExtentX        =   20638
      _ExtentY        =   1667
      BackColor       =   14737632
      BorderStyle     =   1
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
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
      Picture         =   "Tabela_NaturezaOperacao.frx":2271
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   9600
      TabIndex        =   22
      Top             =   7680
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
      Picture         =   "Tabela_NaturezaOperacao.frx":228D
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "Tabela_NaturezaOperacao.frx":2476
      Top             =   7800
      Width           =   5700
   End
End
Attribute VB_Name = "TabelaNaturezaOperacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstNaturezaOperacao As New ADODB.Recordset
Dim pRecordCountActual
Dim LiNaturezaOperacaoID As ListItem
Dim CountControl As Integer
Dim CampoID As String
Dim TabelaListView As String
Private myWhoTable As Variant

Public Property Get PassVarWhoTable() As Variant
        PassVarWhoTable = myWhoTable
End Property

Public Property Let PassVarWhoTable(ByVal vNewValue As Variant)
         myWhoTable = vNewValue
End Property

Private Sub STitle()
        With ListViewNaturezaOperacao
             .ColumnHeaders.Clear
             .ListItems.Clear
             .ColumnHeaders.Add , , "ID", 0
             .ColumnHeaders.Add , , "Descrição", 8300, lvwColumnLeft
             .ColumnHeaders.Add , , "CFOP", 1000, lvwColumnRight
         End With
End Sub

Private Sub SPosicionamento()
         On Error Resume Next
        
          With rstNaturezaOperacao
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
        S_Reports "rptTabelaNaturezaOperacao.rpt", "Tabela_CFOP", cOpcaoDireta, IIf(Trim(txtIDNaturezaOperacao.Text) = vbNullString, 0, txtIDNaturezaOperacao.Text)
        S_EndOFMessage
End Sub

Private Sub SViewNaturezaOperacao()
        On Error GoTo errorSView
        Let SqlView = "ID_CFOP=" & ListViewNaturezaOperacao.SelectedItem.Text
        With rstNaturezaOperacao
             If .RecordCount > 0 Then .MoveFirst
             .Find SqlView
             If Not .EOF Then SToLoad
        End With
errorSView:
    S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SListViewNaturezaOperacao()
        S_Message "Carregando Consulta..."
                  Dim rstListViewNaturezaOperacao As New ADODB.Recordset
                  Dim cmdListViewNaturezaOperacao As New ADODB.Command
                  
                  Set cmdListViewNaturezaOperacao.ActiveConnection = CnnConexao
                      cmdListViewNaturezaOperacao.CommandText = "Pesquisa_CFOPDescricao"
                  Set rstListViewNaturezaOperacao = cmdListViewNaturezaOperacao.Execute(, , adCmdStoredProc)
                  
       
                  STitle
                     
        S_Message "Carga de registro..."
                  With rstListViewNaturezaOperacao
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiNaturezaOperacaoID = ListViewNaturezaOperacao.ListItems.Add(, "ID" & Str(.Fields(0)), .Fields(0))
                                   LiNaturezaOperacaoID.SubItems(1) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                   LiNaturezaOperacaoID.SubItems(2) = IIf(IsNull(!CFOP), 0, !CFOP)
                                  
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewNaturezaOperacao.Close
        Set rstListViewNaturezaOperacao = Nothing
        Set cmdListViewNaturezaOperacao = Nothing
        S_ListViewColor Me, ListViewNaturezaOperacao, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstNaturezaOperacao, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstNaturezaOperacao, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstNaturezaOperacao, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstNaturezaOperacao, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToExclude()
        On Error GoTo errGoSToExclude

        If Trim(txtIDNaturezaOperacao.Text) = vbNullString Then
           S_ErroBox "Sem Natureza de Operação ativo...", "Para poder excluir é necessário que a Natureza de Operação esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If
                    
        If MsgBox("Deseja realmente Excluir ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
                    
        S_Message "Excluindo registro..."
                   If F_ExcludeRegister("Tabela_CFOP", txtIDNaturezaOperacao.Text, "CFOP") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewNaturezaOperacao
                  rstNaturezaOperacao.Requery
                    
GoSToExcluse:
        S_EndOFMessage
        Exit Sub

errGoSToExclude:
        S_EndOFMessage
End Sub
Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
End Sub
Private Sub SToSave()
        On Error GoTo errGoSToSave

        S_Message "Consistindo dados para gravação..."
                    If Not FNaturezaOperacao("Descricao") Then Exit Sub
                    
        S_Message "Gravando..."
                  With rstNaturezaOperacao
                       If Trim(txtIDNaturezaOperacao.Text) = vbNullString Then
                           .AddNew
                       Else
                            .Find "ID_CFOP=" & txtIDNaturezaOperacao.Text, , adSearchBackward
                            If Not rstNaturezaOperacao.EOF Then
                               If MsgBox("Natureza de Operação já existe. Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                            Else
                                .AddNew
                            End If
                        End If
                        !DescricaoResumida = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                        !CFOP = IIf(Trim(txtCfop.Text) = vbNullString, Null, txtCfop.Text)
                       '!GeraFaturamento = OptGeraFaturamento.Value
                        If IsNull(!DataCadastro) Then !DataCadastro = Date
                        .Update
                        
                        SPosicionamento
                  End With
                  MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                  SToNew
        SListViewNaturezaOperacao
        
        S_LockButton Me, False
        
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
End Sub

Private Sub SToNew()
        Dim Controles As Control
        
        On Error GoTo errGoSToNew
        
        S_Message "Limpando campos para novas entradas..."
                For Each Controles In Me.Controls
                     If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                Next
                txtCfop.SetFocus
        
        S_LockButton Me, False
        Let pRecordCountActual = rstNaturezaOperacao.RecordCount
        S_ShotCutKeyBaseboard rstNaturezaOperacao.AbsolutePosition, rstNaturezaOperacao.RecordCount, Me
        
        S_EndOFMessage
        Exit Sub
        
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
        On Error GoTo errGoSToLoad
        
        SToNew
        
        With rstNaturezaOperacao
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
                          txtIDNaturezaOperacao.Text = !ID_CFOP
                          txtDescricao.Text = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                          txtCfop.Text = IIf(IsNull(!CFOP), vbNullString, !CFOP)
                          If IsNull(!DataCadastro) Then !DataCadastro = Date
                               
                          S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With
        
GoSToLoad:
        S_EndOFMessage
        Exit Sub
        
errGoSToLoad:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Function FNaturezaOperacao(Aba As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "Descricao"
                    If Trim(txtDescricao.Text) = vbNullString Then
                       S_ErroBox "A Descrição não foi preenchida...", _
                                 "Informe a Descrição da Natureza de Operação.", _
                                 "Validação de Campo - Descrição."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case Aba
                  Case "Descricao": txtDescricao.SetFocus
           End Select
        End If
        
        FNaturezaOperacao = Flag
        S_EndOFMessage
End Function

Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = McroundbuttonRodape.ToolTipText
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
       'KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: SToReport
               Case vbKeyF5: SToSearch
               Case vbKeyF6: SToExclude
               Case vbKeyF7: SToSave
               Case vbKeyF8: SToNew
               Case vbKeyHome: If Shift = 1 Then SToNextRegister
               Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
               Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
               Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
               Case vbKeyEscape: SToExit
               Case vbKeyControl:  txtDescricao.SetFocus
           End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
                          
        S_Message "Janela da Tabela - " & myWhoTable
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Natureza de Operação", "Natureza de Operação", True, True
                  Show
                  Me.Top = 60
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Tabela_CFOP") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlView = "Select * From Tabela_CFOP " & _
                                "Where FlagExclusao=False " & _
                                "order by DescricaoResumida"
                                            
        S_Message "Abrindo banco de dados..."
                  Set rstNaturezaOperacao = CreateObject("ADODB.RecordSet")
                  Set rstNaturezaOperacao.ActiveConnection = CnnConexao
                      rstNaturezaOperacao.Open SqlView, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuração local..."
                  S_LockButton Me, False
                  Let CountControl = 1
                  S_ShotCutKeyBaseboard rstNaturezaOperacao.AbsolutePosition, rstNaturezaOperacao.RecordCount, Me
                  Let pRecordCountActual = rstNaturezaOperacao.RecordCount
                  SListViewNaturezaOperacao
        
        S_Message "Posicionamento de registro..."
                  txtCfop.SetFocus
                    
errGoForm_Load:
        S_EndOFMessage
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstNaturezaOperacao.Close
        Set rstNaturezaOperacao = Nothing
End Sub

Private Sub ListViewNaturezaOperacao_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewNaturezaOperacao, ColumnHeader.Index - 1
End Sub

Private Sub ListViewNaturezaOperacao_DblClick()
        SViewNaturezaOperacao
End Sub

Private Sub ListViewNaturezaOperacao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewNaturezaOperacao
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
               Case 5: SToSearch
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
        S_Message "Ativando auto busca pelo ID da Natureza de Operação..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstNaturezaOperacao
                          If .RecordCount > 0 Then .MoveFirst
                          .Find "ID_CFOP=" & txtAutomatico.Text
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
        If KeyAscii = vbKeyReturn Then SToSave
          
End Sub

Private Sub txtDescricao_LostFocus()
        txtDescricao.BackColor = IniColorLostFocus
End Sub

Private Sub txtCfop_Change()
        S_LockButton Me, True
End Sub

Private Sub txtCfop_GotFocus()
        With txtCfop
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCfop_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If Trim(txtIDNaturezaOperacao.Text) = vbNullString Then
              With rstNaturezaOperacao
                   .Find "CFOP ='" & txtCfop.Text & "'"
                   If Not .EOF Then
                      SToLoad
                   Else
                      txtDescricao.SetFocus
                   End If
              End With
           Else
              txtDescricao.SetFocus
           End If
        End If
End Sub

Private Sub txtCfop_LostFocus()
        txtCfop.BackColor = IniColorLostFocus
End Sub



