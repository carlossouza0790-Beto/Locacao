VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form TabelaStatusPatrimonio 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Tabela Status Patrimonio"
   ClientHeight    =   8280
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11580
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Tabela_StatusPatrimonio.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8280
   ScaleWidth      =   11580
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0000FF00&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   0
      ScaleHeight     =   315
      ScaleWidth      =   915
      TabIndex        =   17
      Top             =   0
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame FrameBloqueio 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6615
      Index           =   0
      Left            =   120
      TabIndex        =   9
      Top             =   960
      Width           =   9855
      Begin VB.CheckBox CheckBloqueiaPatrimonio 
         Caption         =   "Bloqueia o Patrimonio"
         ForeColor       =   &H00404040&
         Height          =   195
         Left            =   120
         TabIndex        =   18
         Top             =   840
         Width           =   3255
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
         TabIndex        =   12
         Top             =   2280
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtIDStatus 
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
         TabIndex        =   11
         Top             =   1920
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox txtDescricao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   10
         ToolTipText     =   "Informe a descrição do Status"
         Top             =   480
         Width           =   9615
      End
      Begin MSComctlLib.ListView ListView 
         Height          =   5295
         Left            =   120
         TabIndex        =   13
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
         Caption         =   "Status:"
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
         Left            =   120
         TabIndex        =   14
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   240
         Width           =   720
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   10080
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   0
      Top             =   1080
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   1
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
         Picture         =   "Tabela_StatusPatrimonio.frx":3AFA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   2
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
         Picture         =   "Tabela_StatusPatrimonio.frx":3CD2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   3
         ToolTipText     =   "Exclusão do Status"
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
         Picture         =   "Tabela_StatusPatrimonio.frx":3EDB
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   4
         ToolTipText     =   "Gravar ou Alterar um Status"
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
         Picture         =   "Tabela_StatusPatrimonio.frx":40C2
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Incluir um novo Status"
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
         Picture         =   "Tabela_StatusPatrimonio.frx":424D
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   6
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
         Picture         =   "Tabela_StatusPatrimonio.frx":43E7
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   7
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
         Picture         =   "Tabela_StatusPatrimonio.frx":45F3
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   8
         ToolTipText     =   "Sair do cadastro de Status"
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
         Picture         =   "Tabela_StatusPatrimonio.frx":47CD
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   945
      Left            =   0
      TabIndex        =   15
      Top             =   0
      Width           =   11580
      _ExtentX        =   20426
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
      Picture         =   "Tabela_StatusPatrimonio.frx":49C1
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   9600
      TabIndex        =   16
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
      Picture         =   "Tabela_StatusPatrimonio.frx":49DD
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "Tabela_StatusPatrimonio.frx":4BC6
      Top             =   7800
      Width           =   5700
   End
End
Attribute VB_Name = "TabelaStatusPatrimonio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstStatusPatrimonio As New ADODB.Recordset
Dim pRecordCountActual
Dim LiStatusID As ListItem

Private Sub STitle()
        With ListView
             .ColumnHeaders.Clear
             .ListItems.Clear
             .ColumnHeaders.Add , , "ID", 0
             .ColumnHeaders.Add , , "Descrição", 7500, lvwColumnLeft
             .ColumnHeaders.Add , , "Bloqueia", 2000, lvwColumnLeft
         End With
End Sub

Private Sub SPosicionamento()
         On Error Resume Next
        
          With rstStatusPatrimonio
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

Private Sub SView()
        On Error GoTo errorSView
        
        Let SqlView = "ID_StatusPatrimonio =" & ListView.SelectedItem.Text
        With rstStatusPatrimonio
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

Private Sub SListView()
        S_Message "Carregando Consulta..."
                  Dim rstListView As New ADODB.Recordset
                  Dim cmdListView As New ADODB.Command
                  
                  Set cmdListView.ActiveConnection = CnnConexao
                      cmdListView.CommandText = "Pesquisa_StatusPatrimonio"
                  Set rstListView = cmdListView.Execute(, , adCmdStoredProc)
                  
        S_Message "Cria o cabecalho..."
                  STitle
                     
        S_Message "Carga de registro..."
                  With rstListView
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiStatusID = ListView.ListItems.Add(, "ID" & Str(.Fields(0)), .Fields(0))
                                   LiStatusID.SubItems(1) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                   LiStatusID.SubItems(2) = IIf(!FlagBloqueiaPatrimonio, "BLOQUEIA", "NÃO BLOQUEIA")
                                  
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListView.Close
        Set rstListView = Nothing
        Set cmdListView = Nothing
        S_ListViewColor Me, ListView, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstStatusPatrimonio, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstStatusPatrimonio, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstStatusPatrimonio, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstStatusPatrimonio, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToExclude()
        On Error GoTo GoSToExcluse

        If Trim(txtIDStatus.Text) = vbNullString Then
           S_ErroBox "Sem Status do Patrimonio ativo...", "Para poder excluir é necessário que o Status do Patrimonio esteja ativo em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If
                    
        If MsgBox("Deseja realmente Excluir ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
                    
        S_Message "Excluindo registro..."
                   If F_ExcludeRegister("Tabela_StatusPatrimonio", txtIDStatus.Text, "StatusPatrimonio") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListView
                  rstStatusPatrimonio.Requery
                    
GoSToExcluse:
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
        On Error GoTo GoSToSave

        S_Message "Consistindo dados para gravação..."
                    If Not FNaturezaOperacao("Descricao") Then Exit Sub
                    
        S_Message "Gravando..."
                  With rstStatusPatrimonio
                       If Trim(txtIDStatus.Text) = vbNullString Then
                           .AddNew
                       Else
                            .Find "ID_StatusPatrimonio=" & txtIDStatus.Text, , adSearchBackward
                            If Not rstStatusPatrimonio.EOF Then
                               If MsgBox("Status já existe. Deseja altera-lo?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                            Else
                                .AddNew
                            End If
                        End If
                        !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                        !FlagBloqueiaPatrimonio = CheckBloqueiaPatrimonio.Value
                        If IsNull(!DataCadastro) Then !DataCadastro = Date
                        .Update
                        SPosicionamento
                  End With
                  MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                  SToNew
        SListView
        
GoSToSave:
        S_EndOFMessage
End Sub

Private Sub SToNew()
        Dim Controles As Control
        
        On Error GoTo errGoSToNew
        
        For Each Controles In Me.Controls
             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        CheckBloqueiaPatrimonio.Value = 0
        txtDescricao.SetFocus
        Let pRecordCountActual = rstStatusPatrimonio.RecordCount
        S_ShotCutKeyBaseboard rstStatusPatrimonio.AbsolutePosition, rstStatusPatrimonio.RecordCount, Me
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
        On Error GoTo GoSToLoad
        
        SToNew
        
        With rstStatusPatrimonio
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
                          txtIDStatus.Text = !ID_StatusPatrimonio
                          txtDescricao.Text = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                          CheckBloqueiaPatrimonio.Value = IIf(!FlagBloqueiaPatrimonio, 1, 0)
                          If IsNull(!DataCadastro) Then !DataCadastro = Date
                               
                          S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With
GoSToLoad:
        S_EndOFMessage
End Sub

Private Function FNaturezaOperacao(Aba As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "Descricao"
                    If Trim(txtDescricao.Text) = vbNullString Then
                       S_ErroBox "A Descrição não foi preenchida...", _
                                 "Informe a Descrição Status do Patrimonio.", _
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
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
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
                          
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Status do Patrimonio", "Status do Patrimonio", False, True
                  Show
                  Me.Top = 60
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Tabela_StatusPatrimonio") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlView = "Select * From Tabela_StatusPatrimonio " & _
                                "Where FlagExclusao=False " & _
                                "order by Descricao"
                                            
        S_Message "Abrindo banco de dados..."
                  Set rstStatusPatrimonio = CreateObject("ADODB.RecordSet")
                  Set rstStatusPatrimonio.ActiveConnection = CnnConexao
                      rstStatusPatrimonio.Open SqlView, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuração local..."
                  S_ShotCutKeyBaseboard rstStatusPatrimonio.AbsolutePosition, rstStatusPatrimonio.RecordCount, Me
                  Let pRecordCountActual = rstStatusPatrimonio.RecordCount
                  SListView
        
        S_Message "Posicionamento de registro..."
                  txtDescricao.SetFocus
errGoForm_Load:
        S_EndOFMessage
         Exit Sub
GoF_ResearchTables:
         S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstStatusPatrimonio.Close
        Set rstStatusPatrimonio = Nothing
End Sub

Private Sub ListView_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListView, ColumnHeader.Index - 1
End Sub

Private Sub ListView_DblClick()
        SView
End Sub

Private Sub ListView_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SView
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave
               Case 6: SToExclude
               Case 5: SToSearch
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
                     With rstStatusPatrimonio
                          If .RecordCount > 0 Then .MoveFirst
                          .Find "ID_StatusPatrimonio=" & txtAutomatico.Text
                          If Not .EOF Then SToLoad
                     End With
                  End If
                    
        S_EndOFMessage
End Sub


Private Sub txtDescricao_Change()
        Me.Caption = VersaoWin & "  " & txtDescricao.Text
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






