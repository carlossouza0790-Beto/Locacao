VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form Cadastro_Servicos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Serviços"
   ClientHeight    =   8625
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   13755
   Icon            =   "Cadastro_Servicos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8625
   ScaleWidth      =   13755
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameBloqueio 
      Height          =   6975
      Index           =   0
      Left            =   120
      TabIndex        =   11
      Top             =   960
      Width           =   11655
      Begin VB.TextBox txtValor 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1440
         MaxLength       =   10
         TabIndex        =   17
         ToolTipText     =   "Valor do Serviço"
         Top             =   960
         Width           =   975
      End
      Begin VB.TextBox txtIDServico 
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
         TabIndex        =   16
         Top             =   2400
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1440
         MaxLength       =   10
         TabIndex        =   15
         ToolTipText     =   "Código do Serviço"
         Top             =   240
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
         TabIndex        =   14
         Top             =   1320
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   0
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   13
         Top             =   1800
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox txtDescricao 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1440
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   12
         ToolTipText     =   "Informe a descrição do serviço"
         Top             =   600
         Width           =   9255
      End
      Begin MSComctlLib.ListView ListViewServicos 
         Height          =   5535
         Left            =   120
         TabIndex        =   18
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   1320
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   9763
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
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   0
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor:"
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
         Height          =   240
         Index           =   1
         Left            =   720
         TabIndex        =   21
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   960
         Width           =   585
      End
      Begin VB.Label labTitulo 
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
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   0
         Left            =   615
         TabIndex        =   20
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   270
         Width           =   750
      End
      Begin VB.Label labTitulo 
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
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   2
         Left            =   360
         TabIndex        =   19
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   630
         Width           =   1050
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6375
      Left            =   11880
      ScaleHeight     =   6375
      ScaleWidth      =   1695
      TabIndex        =   0
      Top             =   1080
      Width           =   1695
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   1
         ToolTipText     =   "Relatórios"
         Top             =   1320
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Relatório"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Servicos.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   2
         ToolTipText     =   "Pesquisa"
         Top             =   2280
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Pesquisa"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Servicos.frx":0E97
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   3
         ToolTipText     =   "Exclusão de cliente."
         Top             =   3120
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Excluir   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Servicos.frx":10A0
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   4
         ToolTipText     =   "Gravar ou Alterar um cliente."
         Top             =   3960
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Gravar   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Servicos.frx":1287
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Incluir um novo cliente"
         Top             =   4800
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Novo    "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Servicos.frx":1412
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Sair do cadastro de cliente."
         Top             =   5760
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Sair        "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Servicos.frx":15F7
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   990
         TabIndex        =   7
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
         Picture         =   "Cadastro_Servicos.frx":17EB
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   960
         TabIndex        =   8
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
         Picture         =   "Cadastro_Servicos.frx":19C3
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   120
         TabIndex        =   9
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
         Picture         =   "Cadastro_Servicos.frx":1BCC
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   120
         TabIndex        =   10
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
         Picture         =   "Cadastro_Servicos.frx":1DD8
         BackColor       =   14215660
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   945
      Left            =   0
      TabIndex        =   22
      Top             =   0
      Width           =   13755
      _ExtentX        =   24262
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
      Picture         =   "Cadastro_Servicos.frx":1FB2
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   11520
      TabIndex        =   23
      Top             =   8040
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
      Picture         =   "Cadastro_Servicos.frx":1FCE
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image2 
      Height          =   315
      Left            =   120
      Picture         =   "Cadastro_Servicos.frx":2180
      Top             =   8160
      Width           =   5700
   End
End
Attribute VB_Name = "Cadastro_Servicos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstServicos As New ADODB.Recordset
Dim pRecordCountActual
Dim LiservicosID As ListItem
Private myWhoTable As Variant

Public Property Get PassVarWhoTable() As Variant
        PassVarWhoTable = myWhoTable
End Property

Public Property Let PassVarWhoTable(ByVal vNewValue As Variant)
         myWhoTable = vNewValue
End Property

Private Sub STitle()
        With ListViewServicos
             .ColumnHeaders.Clear
             .ListItems.Clear
             .ColumnHeaders.Add , , "ID", 0
             .ColumnHeaders.Add , , "Código", 800, lvwColumnLeft
             .ColumnHeaders.Add , , "Descrição", 10400, lvwColumnLeft
         End With
End Sub

Private Sub SPosicionamento()
          On Error Resume Next
        
          With rstServicos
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
        S_Reports "rptServicos.rpt", "Cadastro_Servicos", cOpcaoDireta, IIf(Trim(txtIDServico.Text) = vbNullString, 0, txtIDServico.Text)
        S_EndOFMessage
End Sub

Private Sub SViewServicos()
        Let SqlView = "ID_Servico =" & ListViewServicos.SelectedItem.Text
        With rstServicos
             If .RecordCount > 0 Then .MoveFirst
             .Find SqlView
             If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SListViewServicos()
        S_Message "Carregando Consulta..."
                  Dim rstListViewServicos As New ADODB.Recordset
                  Dim cmdListViewServicos As New ADODB.Command
                  
                  Set cmdListViewServicos.ActiveConnection = CnnConexao
                      cmdListViewServicos.CommandText = "Pesquisa_Servicos"
                  Set rstListViewServicos = cmdListViewServicos.Execute(, , adCmdStoredProc)
                  
        S_Message "Cria o cabecalho..."
                  STitle
                     
        S_Message "Carga de registro..."
                  With rstListViewServicos
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiservicosID = ListViewServicos.ListItems.Add(, "ID" & Str(.Fields(0)), .Fields(0))
                                   LiservicosID.SubItems(1) = IIf(IsNull(!Codigo), 0, !Codigo)
                                   LiservicosID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                   
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewServicos.Close
        Set rstListViewServicos = Nothing
        Set cmdListViewServicos = Nothing
        S_ListViewColor Me, ListViewServicos, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstServicos, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstServicos, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstServicos, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstServicos, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoForm = "Cadastro_Servicos"
             .PassVarWhoField = myWhoTable
             .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub SToExclude()
        On Error GoTo GoSToExcluse
        

        If Trim(txtIDServico.Text) = vbNullString Then
           S_ErroBox "Sem " & myWhoTable & " ativo...", "Para poder excluir é necessário que o(a) " & myWhoTable & " esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If
                    
        If MsgBox("Deseja realmente Excluir ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
                    
        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Cadastro_Servicos", txtIDServico.Text, "Servico") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewServicos
                  'rstServicos.Requery
                    
GoSToExcluse:
        S_EndOFMessage
End Sub

Private Sub SToSave()
        On Error GoTo GoSToSave

        S_Message "Consistindo dados para gravação..."
                    'If Not FServicos("Codigo") Then Exit Sub
                    If Not FServicos("Nome") Then Exit Sub
                    If txtValor.Text = vbNullString Then txtValor.Text = "0,00"
                    
        S_Message "Gravando..."
                    With rstServicos
                           If Trim(txtIDServico.Text) = vbNullString Then
                               .AddNew
                           Else
                                .Find "ID_Servico =" & txtIDServico.Text, , adSearchBackward
                                If Not rstServicos.EOF Then
                                   If MsgBox("Serviço já existe. Deseja altera-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                Else
                                    .AddNew
                                End If
                            End If
                            !Codigo = IIf(Trim(txtCodigo.Text) = vbNullString, Null, txtCodigo.Text)
                            !Descricao = IIf(Trim(TxtDescricao.Text) = vbNullString, Null, TxtDescricao.Text)
                            !Valor = IIf(Trim(txtValor.Text) = vbNullString, 0, CDbl(txtValor.Text))
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update
                            
                            MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                            SToNew
                            'SPosicionamento
                   End With
                   
        SListViewServicos
        
        S_LockButton Me, False
        
GoSToSave:
        S_EndOFMessage
End Sub

Private Sub SToNew()
        Dim Controles As Control
        
        On Error GoTo errGoSToNew

        For Each Controles In Me.Controls
             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        txtValor.Text = "0,00"
        txtCodigo.SetFocus
        
        S_LockButton Me, False
        Let pRecordCountActual = rstServicos.RecordCount
        S_ShotCutKeyBaseboard rstServicos.AbsolutePosition, rstServicos.RecordCount, Me
        
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
        On Error GoTo errGoSToLoad
        
        With rstServicos
               If .BOF Then GoTo errGoSToLoad
               If .EOF Then GoTo errGoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
               txtIDServico.Text = .Fields(0)
               txtCodigo.Text = IIf(IsNull(!Codigo), vbNullString, F_Zero(!Codigo, 4))
               TxtDescricao.Text = IIf(IsNull(!Descricao), vbNullString, !Descricao)
               txtValor.Text = IIf(IsNull(!Valor), 0, Format(!Valor, cMaskCurrency))
               If IsNull(!DataCadastro) Then !DataCadastro = Date
                     
               S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With
        txtCodigo.SetFocus
        
errGoSToLoad:
        S_EndOFMessage
End Sub

Private Function FServicos(Aba As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "Codigo"
                    If Trim(txtCodigo.Text) = vbNullString Then
                       S_ErroBox "o Codigo não foi preenchido...", _
                                 "Informe o Codigo do serviço.", _
                                 "Validação de Campo - Descrição."
                       Flag = False
                    End If
               Case "Nome"
                    If Trim(TxtDescricao.Text) = vbNullString Then
                       S_ErroBox "A Descrição não foi preenchida...", _
                                 "Informe o Descrição que deseja.", _
                                 "Validação de Campo - Descrição."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case Aba
                  Case "Codigo": txtCodigo.SetFocus
                  Case "Nome": TxtDescricao.SetFocus
           End Select
        End If
        
        FServicos = Flag
        S_EndOFMessage
End Function

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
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
           End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
                
        S_Message "Cadastro de Serviços"
                  Let VersaoWin = "V1.0.0.1 - Cadastro de Serviços "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, NomeCaption, "Cadastro de Serviços", False, True
                  Show
                  Me.Top = 60
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_Servicos") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlView = "Select * from Cadastro_Servicos " & _
                                " Where FlagExclusao =False " & _
                                " Order by Descricao"
                                            
        S_Message "Abrindo banco de dados..."
                  Set rstServicos = CreateObject("ADODB.RecordSet")
                  Set rstServicos.ActiveConnection = CnnConexao
                      rstServicos.Open SqlView, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  S_ShotCutKeyBaseboard rstServicos.AbsolutePosition, rstServicos.RecordCount, Me
                  Let pRecordCountActual = rstServicos.RecordCount
                  SListViewServicos
        
        S_Message "Posicionamento de registro..."
                  SPosicionamento
                  SToNew
                  txtCodigo.SetFocus
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstServicos.Close
        Set rstServicos = Nothing
End Sub

Private Sub ListViewServicos_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewServicos, ColumnHeader.Index - 1
End Sub

Private Sub ListViewServicos_DblClick()
        SViewServicos
End Sub

Private Sub ListViewServicos_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewServicos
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
        S_Message "Ativando auto busca pelo ID do Serviço..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstServicos
                          If .RecordCount > 0 Then .MoveFirst
                          .Find "ID_Servico =" & txtAutomatico.Text
                          If Not .EOF Then SToLoad
                     End With
                  End If
                    
        S_EndOFMessage
End Sub


Private Sub txtCodigo_GotFocus()
        With txtCodigo
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If txtCodigo.Text = "" Then txtCodigo.SetFocus: Exit Sub
           txtCodigo.Text = F_Zero(txtCodigo.Text, 4)
           With rstServicos
                .Find "ID_Servico = " & txtCodigo.Text
                If Not .EOF Then SToLoad
                TxtDescricao.SetFocus
           End With
        End If
End Sub

Private Sub txtCodigo_LostFocus()
        txtCodigo.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescricao_Change()
        Me.Caption = VersaoWin & "  " & TxtDescricao.Text
        S_LockButton Me, True
End Sub

Private Sub txtDescricao_GotFocus()
        With TxtDescricao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValor.SetFocus
End Sub

Private Sub txtDescricao_LostFocus()
        TxtDescricao.BackColor = IniColorLostFocus
End Sub

Private Sub txtValor_GotFocus()
        With txtValor
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtValor.Text = vbNullString Then txtValor.Text = "0,00"
             txtValor.Text = Format(txtValor.Text, cMaskCurrency)
             SToSave
       ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtValor_LostFocus()
        txtValor.BackColor = IniColorLostFocus
End Sub




