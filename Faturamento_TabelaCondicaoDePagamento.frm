VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form FaturamentoTabelaCondicaoDePagamento 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Condições de Pagamento"
   ClientHeight    =   6855
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9960
   Icon            =   "Faturamento_TabelaCondicaoDePagamento.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6855
   ScaleWidth      =   9960
   Begin VB.PictureBox piclogo 
      Height          =   375
      Left            =   120
      Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":030A
      ScaleHeight     =   315
      ScaleWidth      =   675
      TabIndex        =   20
      Top             =   840
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5415
      Left            =   8880
      ScaleHeight     =   5415
      ScaleWidth      =   975
      TabIndex        =   9
      Top             =   960
      Width           =   975
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   510
         TabIndex        =   10
         ToolTipText     =   "Ir para o próximo cliente."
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
         Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":20B54
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   480
         TabIndex        =   11
         ToolTipText     =   "Ir para a último cliente."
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
         Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":217A6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   12
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":223F8
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   13
         ToolTipText     =   "Pesquisa"
         Top             =   2040
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":2801A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   14
         ToolTipText     =   "Exclusão do cliente."
         Top             =   2880
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":28E6C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   15
         ToolTipText     =   "Gravar ou Alterar um Cliente."
         Top             =   3480
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":2AFA6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   16
         ToolTipText     =   "Incluir uma novo Cliente."
         Top             =   4200
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":2B3F8
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   17
         ToolTipText     =   "Ir para a primeiro cliente."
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
         Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":3169E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   18
         ToolTipText     =   "Voltar para o cliente anterior."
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
         Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":322F0
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   19
         ToolTipText     =   "Sair do cadastro de Cliente."
         Top             =   4800
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":32F42
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameCondicaoDePagamento 
      Height          =   5415
      Index           =   0
      Left            =   60
      TabIndex        =   3
      Top             =   960
      Width           =   8775
      Begin VB.TextBox txtCondicaoDePagamento 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   0
         ToolTipText     =   "Informe a Classificação Fiscal."
         Top             =   600
         Width           =   7335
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
         BackColor       =   &H00F0F0F0&
         Height          =   300
         Left            =   1320
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   2
         ToolTipText     =   "Informe o código da Classificação Fiscal."
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox txtIDCondicaoDePagamento 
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
      Begin MSComctlLib.ListView ListViewCondicaoDePagamento 
         Height          =   4335
         Left            =   1320
         TabIndex        =   1
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   960
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   7646
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   0
         BackColor       =   14737632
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   1
         Left            =   105
         TabIndex        =   8
         ToolTipText     =   "Informe a forma de pagamento (seprados por barra)."
         Top             =   630
         Width           =   1140
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   8160
         Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":33394
         Top             =   120
         Width           =   480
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   0
         Left            =   540
         TabIndex        =   5
         ToolTipText     =   "Descrição por extenso da CondicaoDePagamento..."
         Top             =   270
         Width           =   705
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   9960
      _ExtentX        =   17568
      _ExtentY        =   2064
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
      Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":3369E
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   9960
      X2              =   0
      Y1              =   6480
      Y2              =   6480
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   7800
      TabIndex        =   23
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   6480
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   0
      Left            =   9360
      TabIndex        =   22
      ToolTipText     =   "Ajuda. Informações sobre o cadatro de Cliente."
      Top             =   6480
      Width           =   615
      VariousPropertyBits=   19
      PicturePosition =   327683
      Size            =   "1085;661"
      Picture         =   "Faturamento_TabelaCondicaoDePagamento.frx":35FF4
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
End
Attribute VB_Name = "FaturamentoTabelaCondicaoDePagamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Rem ***
' 20/10/06 - Rogério - Diminuir a fonte do caption do banner
Rem ***

Option Explicit
Dim rstCondicaoDePagamento As New ADODB.Recordset
Dim SqlViewCondicaoDePagamento As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiCondicaoDePagamentoID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstCondicaoDePagamento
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
          S_Reports "rptFaturamentoCondicoesDePagamento.rpt", "Faturamento_TabelaCondicoesDePagamento", cOpcaoDireta, IIf(Trim(txtIDCondicaoDePagamento.Text) = vbNullString, 0, txtIDCondicaoDePagamento.Text)
          S_EndOFMessage
End Sub

Private Sub SViewCondicaoDePagamento()
        Dim Criterio As String
        
        Let Criterio = "ID_CondicaoDePagamento=" & Trim(Mid((ListViewCondicaoDePagamento.SelectedItem.Key), 4, Len(ListViewCondicaoDePagamento.SelectedItem.Key) - 3))
        
        With rstCondicaoDePagamento
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SListViewCondicaoDePagamento()
        S_Message "Carregando Consulta..."
                  Dim rstListViewCondicaoDePagamento As New ADODB.Recordset
                  Dim cmdListViewCondicaoDePagamento As New ADODB.Command

                  Set cmdListViewCondicaoDePagamento.ActiveConnection = CnnConexao
                      cmdListViewCondicaoDePagamento.CommandText = "SPFaturamento_ListViewTabelaCondicaoDePagamento"
                  Set rstListViewCondicaoDePagamento = cmdListViewCondicaoDePagamento.Execute(, Array(EmpresaID), adCmdStoredProc)
                  
        S_Message "Cria o cabecalho..."
                    With ListViewCondicaoDePagamento
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Código", 800, lvwColumnRight
                           .ColumnHeaders.Add , , "Descrição", 6000, lvwColumnLeft
                     End With
                     
        S_Message "Carga de registro..."
                  With rstListViewCondicaoDePagamento
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiCondicaoDePagamentoID = ListViewCondicaoDePagamento.ListItems.Add(, "ID" & Str(!ID_CondicaoDePagamento), !ID_CondicaoDePagamento)
                                   LiCondicaoDePagamentoID.SubItems(1) = F_Zero(CStr(IIf(IsNull(!ID_CondicaoDePagamento), vbNullString, !ID_CondicaoDePagamento)), 4)
                                   LiCondicaoDePagamentoID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                   
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewCondicaoDePagamento.Close
        Set rstListViewCondicaoDePagamento = Nothing
        Set cmdListViewCondicaoDePagamento = Nothing
        S_ListViewColor Me, ListViewCondicaoDePagamento, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
         If F_MoveRegister(rstCondicaoDePagamento, MOVE_FIRST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToPreviousRegister()
         If F_MoveRegister(rstCondicaoDePagamento, MOVE_PREVIOUS, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToNextRegister()
         If F_MoveRegister(rstCondicaoDePagamento, MOVE_NEXT, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToLastRegister()
         If F_MoveRegister(rstCondicaoDePagamento, MOVE_LAST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
               .PassVarWhoParameters = "Faturamento_TabelaCondicoesDePagamento|ID_CondicaoDePagamento/Descricao|ID_CondicaoDePagamento/Descricao|0|2"
               .Show
        End With
        S_EndOFMessage
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           ''on error GoTo 0
        Else
           ''on error GoTo errGoSToExclude
        End If

        If Trim(txtIDCondicaoDePagamento.Text) = vbNullString Then
           S_ErroBox "Sem Condição de Pagamento ativa...", "Para poder excluir é necessário que a Condição de Pagamento esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If
                    
        If MsgBox("Deseja realmente Excluir esta Condição de Pagamento ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
                    
        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Tabela_CondicaoDePagamento", txtIDCondicaoDePagamento.Text, "CondicaoDePagamento") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewCondicaoDePagamento
                    
GoSToExcluse:
        S_EndOFMessage
        Exit Sub

errGoSToExclude:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToExclude", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           ''on error GoTo 0
        Else
           ''on error GoTo errGoSToSave
        End If

        S_Message "Consistindo  dados para gravação..."
                    If Not FCondicaoDePagamento("CondicaoDePagamento") Then Exit Sub
                    
        S_Message "Gravando..."
                    With rstCondicaoDePagamento
                           If Trim(txtIDCondicaoDePagamento.Text) = vbNullString Then
                               .AddNew
                           Else
                               .Find "ID_CondicaoDePagamento=" & txtIDCondicaoDePagamento.Text, , adSearchBackward
                               If Not rstCondicaoDePagamento.EOF Then
                                  If MsgBox("Condição de Pagamento já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                               Else
                                  .AddNew
                               End If
                            End If
                    
                            !ID_Empresa = EmpresaID
                            !Descricao = IIf(Trim(txtCondicaoDePagamento.Text) = vbNullString, Null, txtCondicaoDePagamento.Text)
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update
                            
                            SPosicionamento
                   End With
                   
        SListViewCondicaoDePagamento
        
        S_LockButton Me, False
        
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToSave", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToNew()
        Dim Controles As Control
        
        If IniToEnvironmentTratamentoDeErros Then
           ''on error GoTo 0
        Else
           ''on error GoTo errGoSToNew
        End If
        
        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                        Next
                        txtCondicaoDePagamento.SetFocus
        
        S_LockButton Me, False
        Let pRecordCountActual = rstCondicaoDePagamento.RecordCount
        S_ShotCutKeyBaseboard rstCondicaoDePagamento.AbsolutePosition, rstCondicaoDePagamento.RecordCount, Me
        
        S_EndOFMessage
        Exit Sub
        
errGoSToNew:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToNew", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToLoad()
           If IniToEnvironmentTratamentoDeErros Then
              ''on error GoTo 0
           Else
               ''on error GoTo errGoSToLoad
           End If
        
        SToNew
        
        With rstCondicaoDePagamento
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
                          txtIDCondicaoDePagamento.Text = !ID_CondicaoDePagamento
                          txtCodigo.Text = F_Zero(CStr(!ID_CondicaoDePagamento), 4)
                          txtCondicaoDePagamento.Text = IIf(IsNull(!Descricao), vbNullString, !Descricao)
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

Private Function FCondicaoDePagamento(Aba As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "CondicaoDePagamento"
                    If Trim(txtCondicaoDePagamento.Text) = vbNullString Then
                       S_ErroBox "A Condição de Pagamento não foi preenchida...", _
                                 "Informe o código da Condição de Pagamento que deseja.", _
                                 "Validação de Campo - Condição de Pagamento."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case Aba
                  Case "CondicaoDePagamento": txtCondicaoDePagamento.SetFocus
           End Select
        End If
        
        FCondicaoDePagamento = Flag
        S_EndOFMessage
End Function

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
                  Case vbKeyF4: SToReport
                  Case vbKeyF5: SToSearch
                  Case vbKeyF6: SToExclude
                  Case vbKeyF7: SToSave
                  Case vbKeyF8:  SToNew
                  Case vbKeyHome: If Shift = 1 Then SToNextRegister
                  Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
                  Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
                  Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
                  Case vbKeyEscape: SToExit
                  Case vbKeyControl
                          Let CountControl = CountControl + 1
                          Select Case CountControl
                                    Case 0: txtCondicaoDePagamento.SetFocus
                                    Case 1: ListViewCondicaoDePagamento.SetFocus
                                    Case Else
                                           Let CountControl = 0
                                           txtCondicaoDePagamento.SetFocus
                          End Select
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           '''on error GoTo 0
        Else
           '''on error GoTo errGoForm_Load
        End If
        
        S_Message "Janela da Tabela de Condição de Pagamento..."
                  Let VersaoWin = "V1.0.0.2 "
                  S_CenterFormsSon GestaoEmpresarial, Me, 800
                  If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                  Me.Caption = VersaoWin
                  
                  With mctopbannerTela
                       Set .PictureBackground = piclogo.Picture
                       Set .Picture = GestaoEmpresarial.PictureBanner.Picture
                       .Height = 915
                       .BannerCaption = "Tabela de Condição de Pagamento."
                       .BannerDescription = "Condição de Pagamento"
                       .FontCaption = 8
                       .FontDescription = 8
                  End With
                  S_BackColor Me
                  S_ToolsTipText Me, "Codição de Pagamento", False
                  txtCodigo.BackColor = RGB(192, 223, 239)
                  Show
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Faturamento_TabelaCondicoesDePagamento") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewCondicaoDePagamento = "Select * " & _
                                                   "From Faturamento_TabelaCondicoesDePagamento " & _
                                                   "Where (((Faturamento_TabelaCondicoesDePagamento.FlagExclusao)=False) and ((Faturamento_TabelaCondicoesDePagamento.ID_Empresa)=" & EmpresaID & ")) " & _
                                                   "Order By Faturamento_TabelaCondicoesDePagamento.Descricao"
                                            
        S_Message "Abrindo banco de dados..."
                  Set rstCondicaoDePagamento = CreateObject("ADODB.RecordSet")
                  Set rstCondicaoDePagamento.ActiveConnection = CnnConexao
                  rstCondicaoDePagamento.Open SqlViewCondicaoDePagamento, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  Let CountControl = 1
                  S_ShotCutKeyBaseboard rstCondicaoDePagamento.AbsolutePosition, rstCondicaoDePagamento.RecordCount, Me
                  Let pRecordCountActual = rstCondicaoDePagamento.RecordCount
                  SListViewCondicaoDePagamento
        
        S_Message "Posicionamento de registro..."
                  SPosicionamento
        
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            Exit Sub
                    
errGoForm_Load:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        ''on error Resume Next
        
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
        
        If IniRegisterRecordAny And lSave Then SToSave

        rstCondicaoDePagamento.Close
        Set rstCondicaoDePagamento = Nothing
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\GestaoEmpresarial.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewCondicaoDePagamento_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewCondicaoDePagamento, ColumnHeader.Index - 1
End Sub

Private Sub ListViewCondicaoDePagamento_DblClick()
        SViewCondicaoDePagamento
End Sub

Private Sub ListViewCondicaoDePagamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SViewCondicaoDePagamento
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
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

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do CondicaoDePagamento..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstCondicaoDePagamento
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_CondicaoDePagamento=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If
                    
        S_EndOFMessage
End Sub

Private Sub txtCondicaoDePagamento_Change()
        S_LockButton Me, True
End Sub

Private Sub txtCondicaoDePagamento_GotFocus()
        With txtCondicaoDePagamento
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCondicaoDePagamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FCondicaoDePagamento("CondicaoDePagamento") Then
               With rstCondicaoDePagamento
                    If .RecordCount > 0 Then .MoveFirst
                    .Find "Descricao='" & txtCondicaoDePagamento.Text & "'"
                    If Not .EOF Then SToLoad
               End With
            End If
            If IniRegisterFieldLast Then SToSave
        ElseIf KeyAscii <> 8 And KeyAscii < 47 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCondicaoDePagamento_LostFocus()
        txtCondicaoDePagamento.BackColor = IniColorLostFocus
End Sub
