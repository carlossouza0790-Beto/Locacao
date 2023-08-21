VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form Vendas_CadastroFuros 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Furos"
   ClientHeight    =   8100
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11250
   Icon            =   "Vendas_Cadastro_Furos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8100
   ScaleWidth      =   11250
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   9720
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   12
      Top             =   1080
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   13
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
         Picture         =   "Vendas_Cadastro_Furos.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   14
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
         Picture         =   "Vendas_Cadastro_Furos.frx":0E72
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   15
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
         Picture         =   "Vendas_Cadastro_Furos.frx":107B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   16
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
         Picture         =   "Vendas_Cadastro_Furos.frx":1278
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   17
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
         Picture         =   "Vendas_Cadastro_Furos.frx":1481
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   18
         ToolTipText     =   "Gravar ou Alterar um Grupo e SubGrupo"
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
         Picture         =   "Vendas_Cadastro_Furos.frx":1668
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   19
         ToolTipText     =   "Incluir um novo Grupo e SubGrupo"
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
         Picture         =   "Vendas_Cadastro_Furos.frx":17F3
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   20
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
         Picture         =   "Vendas_Cadastro_Furos.frx":198D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   21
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
         Picture         =   "Vendas_Cadastro_Furos.frx":1B99
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   22
         ToolTipText     =   "Sair do cadastro de Grupos e SubGrupos"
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
         Picture         =   "Vendas_Cadastro_Furos.frx":1D73
         BackColor       =   14215660
      End
   End
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0000FF00&
      Height          =   375
      Left            =   840
      ScaleHeight     =   315
      ScaleWidth      =   795
      TabIndex        =   9
      Top             =   840
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Frame FrameProduto 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000001&
      Height          =   6495
      Index           =   1
      Left            =   120
      TabIndex        =   0
      Top             =   960
      Width           =   9375
      Begin VB.TextBox txtDescricao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2040
         MaxLength       =   50
         TabIndex        =   5
         ToolTipText     =   "Informe a Descrição Resumida do Equipamento."
         Top             =   720
         Width           =   6855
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
         Left            =   240
         MaxLength       =   20
         TabIndex        =   4
         Top             =   1080
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2040
         MaxLength       =   50
         TabIndex        =   3
         ToolTipText     =   "Informe o código do Equipamento."
         Top             =   360
         Width           =   1335
      End
      Begin VB.TextBox txtIDFuro 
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
         Height          =   360
         Left            =   9120
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   240
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox txtPreco 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2040
         MaxLength       =   12
         TabIndex        =   1
         ToolTipText     =   "Informe o peso do Equipamento"
         Top             =   1080
         Width           =   1455
      End
      Begin MSComctlLib.ListView ListViewFuros 
         Height          =   4815
         Left            =   360
         TabIndex        =   11
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   1560
         Width           =   8895
         _ExtentX        =   15690
         _ExtentY        =   8493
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
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição:"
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
         Index           =   8
         Left            =   870
         TabIndex        =   8
         Top             =   720
         Width           =   1050
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Preço:"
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
         Index           =   6
         Left            =   1275
         TabIndex        =   7
         Top             =   1080
         Width           =   645
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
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
         Index           =   2
         Left            =   1170
         TabIndex        =   6
         Top             =   360
         Width           =   750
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
      Picture         =   "Vendas_Cadastro_Furos.frx":1F67
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   9240
      TabIndex        =   23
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
      Picture         =   "Vendas_Cadastro_Furos.frx":1F83
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "Vendas_Cadastro_Furos.frx":216C
      Top             =   7680
      Width           =   5700
   End
End
Attribute VB_Name = "Vendas_CadastroFuros"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstFuros As New ADODB.Recordset
Dim lSave As Boolean
Dim LiFuroID As ListItem
Private myWhoTable As Variant

Private Function S_Senha()
        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "FURO_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "FURO_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "FURO_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "FURO_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "FURO_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "FURO_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "FURO_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "FURO_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "FURO_NEW")

End Function
Public Property Get PassVarWhoTable() As Variant
        PassVarWhoTable = myWhoTable
End Property

Public Property Let PassVarWhoTable(ByVal vNewValue As Variant)
         myWhoTable = vNewValue
End Property

Private Sub SListViewFuros()
        S_Message "Carregando Consulta..."
                  Dim rstListViewFuros As New ADODB.Recordset
                  
                  Let SqlView = "SP_ReturnFuros"
                  Set rstListViewFuros = CreateObject("ADODB.RecordSet")
                  Set rstListViewFuros.ActiveConnection = CnnConexao
                  rstListViewFuros.Open SqlView, , adOpenKeyset, adCmdTable
                  
        S_Message "Cria o cabecalho..."
                    With ListViewFuros
                         .ColumnHeaders.Clear
                         .ListItems.Clear
                         .ColumnHeaders.Add , , "ID", 0
                         .ColumnHeaders.Add , , "Código", 1000, lvwColumnLeft
                         .ColumnHeaders.Add , , "Descrição", 6300, lvwColumnLeft
                         .ColumnHeaders.Add , , "Preço", 1500, lvwColumnLeft
                     End With
                     
        S_Message "Carga de registro..."
                  With rstListViewFuros
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiFuroID = ListViewFuros.ListItems.Add(, "ID" & Str(.Fields(0)), .Fields(0))
                                   LiFuroID.SubItems(1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                   LiFuroID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                   LiFuroID.SubItems(3) = IIf(IsNull(!Preco), vbNullString, Format(!Preco, cMaskCurrency))
                                   
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewFuros.Close
        Set rstListViewFuros = Nothing
        S_ListViewColor Me, ListViewFuros, PictureBg
        S_EndOFMessage
End Sub

Private Sub SViewFuros()
        Let SqlView = "ID_Furo = " & Trim(Mid((ListViewFuros.SelectedItem.Key), 4, Len(ListViewFuros.SelectedItem.Key) - 3))
        With rstFuros
             If .RecordCount > 0 Then .MoveFirst
             .Find SqlView
             If Not .EOF Then SToLoad
        End With
End Sub
Private Sub SToReport()
       S_Reports "rptFuros.rpt", "Cadastro_Furos", cOpcaoDireta, 0
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstFuros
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

Private Sub SToExit()
        Unload Me
End Sub

Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = McroundbuttonRodape.ToolTipText
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
                Case vbKeyF4: If F_Password(IDUsuario, "FURO_REPORT") Then SToReport
                   Case vbKeyF5: If F_Password(IDUsuario, "FURO_SEARCH") Then SToSearch
                   Case vbKeyF6: If Shift = 1 And F_Password(IDUsuario, "FURO_EXCLUDE") Then SToExclude
                   Case vbKeyF7: If F_Password(IDUsuario, "FURO_SAVE") Then SToSave
                   Case vbKeyF8: If F_Password(IDUsuario, "FURO_NEW") Then SToNew
                   Case vbKeyHome: If Shift = 1 And F_Password(IDUsuario, "FURO_MOVEFIRST") Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 And F_Password(IDUsuario, "FURO_MOVEFIRST") Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 And F_Password(IDUsuario, "FURO_MOVEFIRST") Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 And F_Password(IDUsuario, "FURO_MOVEFIRST") Then SToLastRegister
                   Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
     
        On Error GoTo errGoForm_Load
        
        S_Message "Acionando Janela de Furos..."
                  Let VersaoWin = "V1.0.0.2 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Cadastro de Furos", "Furos", False, True
                  Show
                  Me.Top = 120
                  
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_Furos") Then GoTo GoForm_Load
        
                 Let SqlView = "Select * From Cadastro_Furos " & _
                               "Where Cadastro_Furos.FlagExclusao=False " & _
                               "Order By Cadastro_Furos.Descricao"
                         
        S_Message "Abrindo tabela Produtos..."
                   Set rstFuros = CreateObject("ADODB.RecordSet")
                   Set rstFuros.ActiveConnection = CnnConexao
                       rstFuros.Open SqlView, , adOpenKeyset, adCmdTable
                   
        S_Message "Configuraçao local..."
                  S_ShotCutKeyBaseboard rstFuros.AbsolutePosition, rstFuros.RecordCount, Me

        S_Message "Posicionamento de registro..."
                  SToNew
                  SPosicionamento
                  SListViewFuros
                  'S_Senha
                  txtCodigo.SetFocus
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
                  
GoForm_Load:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no FUROo de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstFuros.Close
        Set rstFuros = Nothing
End Sub

Private Sub ListViewFuros_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewFuros, ColumnHeader.Index - 1
End Sub

Private Sub ListViewFuros_DblClick()
        SViewFuros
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
        S_Message "Ativando auto busca pelo ID do Produto..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstFuros
                          If .RecordCount > 0 Then .MoveFirst
                          .Find "ID_Furo=" & txtAutomatico.Text
                          If Not .EOF Then SToLoad
                     End With
                  End If
        S_EndOFMessage
End Sub


Private Sub TxtCodigo_Change()
        lSave = True: S_Buttom "IO", lSave, Me
        S_LockButton Me, True
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then
           If FFuros("Codigo") Then
              With rstFuros
                   txtCodigo.Text = F_Zero(txtCodigo.Text, 3)
                   If .RecordCount > 0 Then .MoveFirst
                   .Find "Codigo='" & txtCodigo.Text & "'"
                   If Not .EOF Then SToLoad
               End With
               txtDescricao.SetFocus
           End If
       End If
End Sub

Private Function FFuros(aField As String) As Boolean
        Dim Flag As Boolean

        Let Flag = True

        Select Case aField
               Case "Codigo"
                        If Trim(txtCodigo.Text) = vbNullString Then
                           S_ErroBox "Código não pode ficar em branco...", _
                                         "Verifique a digitação...", _
                                         "Validação de Campos."
                           Flag = False
                        End If
               Case "Descricao"
                    If Trim(txtDescricao.Text) = vbNullString Then
                        S_ErroBox "Descrição em Branco...", _
                                  "O campo Descrição não pode ficar vazio...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
               Case "Preco"
                        If Trim(txtPreco.Text) = vbNullString Then
                           S_ErroBox "Preço não pode ficar em branco...", _
                                         "Verifique a digitação...", _
                                         "Validação de Campos."
                           Flag = False
                        End If
        End Select

        If Not Flag Then
           Select Case aField
                    Case "Codigo": txtCodigo.SetFocus
                    Case "Descricao": txtDescricao.SetFocus
                    Case "Preco": txtPreco.SetFocus
            End Select
        End If

        FFuros = Flag
End Function

Private Sub txtCodigo_GotFocus()
          txtCodigo.SelLength = txtCodigo.MaxLength
          txtCodigo.BackColor = IniColorGoFocus
End Sub

Private Sub txtCodigo_LostFocus()
          txtCodigo.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescricao_Change()
        Me.Caption = VersaoWin & " " & txtCodigo.Text & "-" & txtDescricao.Text
        lSave = True: S_Buttom "IO", lSave, Me
         S_LockButton Me, True
End Sub

Private Sub txtDescricao_GotFocus()
        With txtDescricao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then txtPreco.SetFocus
End Sub

Private Sub txtDescricao_LostFocus()
        txtDescricao.BackColor = IniColorLostFocus
End Sub

Private Sub SToLoad()
     
        On Error GoTo errGoSToLoad

        SToNew

        If rstFuros.BOF Then Exit Sub
        If rstFuros.EOF Then Exit Sub
        With rstFuros
                txtIDFuro.Text = !ID_Furo
                If Not IsNull(!Codigo) Then txtCodigo.Text = !Codigo
                If Not IsNull(!Descricao) Then txtDescricao.Text = !Descricao
                If Not IsNull(!Preco) Then txtPreco.Text = Format(CDbl(!Preco), cMaskCurrency)
                S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With
errGoSToLoad:
        S_EndOFMessage
End Sub

Private Sub SToNew()
        Dim Controles As Control
       
        On Error GoTo errGoSToNew

        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.id = 0
        Next
        S_ShotCutKeyBaseboard rstFuros.AbsolutePosition, rstFuros.RecordCount, Me
        txtCodigo.SetFocus

        S_LockButton Me, False
       
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyNew": SToNew
               Case "keySave": SToSave
               Case "keyExclude": SToExclude
               Case "keySearch": SToSearch
               Case "keyReport": SToReport
               Case "keyLast": SToLastRegister
               Case "keyNext": SToNextRegister
               Case "keyPrevious": SToPreviousRegister
               Case "keyFirst": SToFirstRegister
        End Select
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstFuros, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstFuros, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstFuros, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstFuros, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
               .PassVarWhoForm = Me.Name
               .PassVarWhoField = "ID"
               .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToExclude()
        On Error GoTo GoSToExclude

        Dim Flag As Boolean

        If Trim(txtIDFuro.Text) = vbNullString Then
           S_ErroBox "Sem Furo ativo...", _
                     "Para poder excluir é necessário que o Furo esteja ativo em tela.", _
                     "Exclusão cancelada..."
           S_EndOFMessage
           Exit Sub
        End If

        If MsgBox("Deseja realmente Excluir este Furo?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Cadastro_Furos", txtIDFuro.Text, "Furo") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  rstFuros.Close
                  S_Message "Abrindo tabela Produtos..."
                            Set rstFuros = CreateObject("ADODB.RecordSet")
                            Set rstFuros.ActiveConnection = CnnConexao
                            rstFuros.Open SqlView, , adOpenKeyset, adCmdTable

GoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SToSave()
     
        On Error GoTo GoSToSave
        S_Message "Consistindo dos dados para gravação..."
        If Not FFuros("Codigo") Then GoTo GoSToSave
        If Not FFuros("Descricao") Then GoTo GoSToSave
        If Not FFuros("Preco") Then GoTo GoSToSave

        S_Message "Gravando..."
                With rstFuros
                       If Trim(txtIDFuro.Text) = vbNullString Then
                          .AddNew
                       Else
                           If .RecordCount > 0 Then .MoveFirst
                           .Find "ID_Furo=" & txtIDFuro.Text
                           If Not .EOF Then
                              If MsgBox("Furo já existe. Deseja altera-lo?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                           Else
                               .AddNew
                           End If
                       End If
                       !ID_Empresa = EmpresaID
                       !Codigo = txtCodigo.Text
                       !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                       !Preco = IIf(Trim(txtPreco.Text) = vbNullString, "0", Replace(Replace(txtPreco.Text, ".", ""), ",", "."))
                       If Not IsNull(!DataCadastro) Then !DataCadastro = Date
                       .Update
                       txtIDFuro.Text = !ID_Furo
                       SPosicionamento
             End With
             SListViewFuros
GoSToSave:
      S_EndOFMessage
End Sub


Private Sub txtPreco_GotFocus()
         With txtPreco
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPreco_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SToSave
End Sub

Private Sub txtPreco_LostFocus()
         txtPreco.BackColor = IniColorLostFocus
End Sub
