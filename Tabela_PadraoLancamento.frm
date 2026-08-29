VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form TabelaPadraoLancamento 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Padrões de Lançamento"
   ClientHeight    =   5100
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9420
   Icon            =   "Tabela_PadraoLancamento.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   5100
   ScaleWidth      =   9420
   Begin VB.Frame Frame1 
      Height          =   3855
      Left            =   0
      TabIndex        =   2
      Top             =   840
      Width           =   9615
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0080FF80&
         Height          =   375
         Left            =   8280
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   10
         Top             =   1200
         Width           =   975
      End
      Begin VB.OptionButton OptionPadraoLancamento 
         Caption         =   "Débito"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   1
         Left            =   6960
         TabIndex        =   9
         Top             =   360
         Width           =   1215
      End
      Begin VB.OptionButton OptionPadraoLancamento 
         Caption         =   "Crédito"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   5640
         TabIndex        =   8
         Top             =   360
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.TextBox txtIDPadraoLancamento 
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
         TabIndex        =   5
         Top             =   1680
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox txtDescricao 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   4
         Top             =   480
         Width           =   3975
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
         Left            =   120
         MaxLength       =   20
         TabIndex        =   3
         Top             =   2280
         Visible         =   0   'False
         Width           =   735
      End
      Begin MSComctlLib.ListView ListViewPadraoLancamento 
         Height          =   2895
         Left            =   1560
         TabIndex        =   6
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   840
         Width           =   6375
         _ExtentX        =   11245
         _ExtentY        =   5106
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
         Caption         =   "Descrição do Padrão de Lançamento"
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
         Index           =   0
         Left            =   1560
         TabIndex        =   7
         ToolTipText     =   "Descrição por extenso da SituacaoTributaria..."
         Top             =   240
         Width           =   3885
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "Tabela_PadraoLancamento.frx":030A
         Top             =   240
         Width           =   480
      End
   End
   Begin MSComctlLib.ImageList imaMenuLocal 
      Left            =   8160
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   10
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_PadraoLancamento.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_PadraoLancamento.frx":0A68
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_PadraoLancamento.frx":6D10
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_PadraoLancamento.frx":7164
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_PadraoLancamento.frx":92A0
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_PadraoLancamento.frx":9B7C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_PadraoLancamento.frx":9FD0
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_PadraoLancamento.frx":A424
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_PadraoLancamento.frx":A878
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_PadraoLancamento.frx":ACCC
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9420
      _ExtentX        =   16616
      _ExtentY        =   1482
      ButtonWidth     =   1508
      ButtonHeight    =   1429
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaMenuLocal"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   13
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Primeiro"
            Key             =   "keyFirst"
            Object.ToolTipText     =   "Navega para o primeiro Padrão de Lançamento.  [Page Up]"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPreviuos"
            Object.ToolTipText     =   "Navega para o Padrão de Lançamento anterior.  [Home]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próximo"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para o próximo Padrão de Lançamento.  [End]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Último"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para o último Padrão de Lançamento.  [Page Down]"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem dos Padrões de Lançamento.  [F4]"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nos Padrões de Lançamento.  [F5]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir um Padrão de Lançamento.  [F6]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Padrão de Lançamento.  [F7]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para um novo Padrão de Lançamento.  [F8]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair da (Tabela) Padrão de Lançamento.  [ESC]"
            ImageIndex      =   1
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   4725
      Width           =   9420
      _ExtentX        =   16616
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_PadraoLancamento.frx":108F0
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nos Padrões de Lançamento.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_PadraoLancamento.frx":111CC
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir um Padrão de Lançamento.  [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_PadraoLancamento.frx":13308
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Padrão de Lançamento.  [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_PadraoLancamento.frx":13764
            Text            =   "F8_Incluir"
            TextSave        =   "F8_Incluir"
            Object.ToolTipText     =   "Limpar os campos para um novo Padrão de Lançamento.  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Tabela_PadraoLancamento.frx":19A0C
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair da (Tabela) Padrão de Lançamento.  [ESC]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   3528
            MinWidth        =   3528
            Picture         =   "Tabela_PadraoLancamento.frx":19E6C
            Object.ToolTipText     =   "Padrão de Lançamento atual. / Quantidade de Padrões de Lançamento."
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "TabelaPadraoLancamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'Dim rstPadraoLancamento As New adodb.Recordset
'Dim SqlViewDescricao As String
'
'Dim lSave As Boolean
'Dim lResearchTables As Boolean
'Dim pRecordCountActual
'Dim LiDescricaoID As ListItem
'Dim CountControl As Integer
'
'Private Sub SViewPadraoLancamento()
'        Dim Criterio As String
'
'        Let Criterio = "ID_Lancamento=" & Trim(Mid((ListViewPadraoLancamento.SelectedItem.Key), 4, Len(ListViewPadraoLancamento.SelectedItem.Key) - 3))
'
'        With rstPadraoLancamento
'               If .RecordCount > 0 Then .MoveFirst
'               .Find Criterio
'               If Not .EOF Then SToLoad
'        End With
'End Sub
'
'Private Sub SPosicionamento()
'             With rstPadraoLancamento
'                    If Not .BOF Or Not .EOF Then
'                       If IniPositioningFirstRegister Then
'                          If .RecordCount > 0 Then .MoveFirst: SToLoad
'                       ElseIf IniPositioningLastRegister Then
'                               If .RecordCount > 0 Then .MoveLast: SToLoad
'                       Else
'                          SToNew
'                       End If
'                   End If
'            End With
'End Sub
'
'Private Sub SOpenTable(argView As String, argFlag As Boolean)
'          If argFlag Then rstPadraoLancamento.Close
'          Set rstPadraoLancamento = CreateObject("ADODB.RecordSet")
'          Set rstPadraoLancamento.ActiveConnection = CnnConexao
'          rstPadraoLancamento.Open argView, , adOpenKeyset, adCmdTable
'End Sub
'
'Private Sub SViewDescricao()
'        Dim Criterio As String
'
'        Let Criterio = "ID_Descricao=" & Trim(Mid((ListViewPadraoLancamento.SelectedItem.Key), 4, Len(ListViewPadraoLancamento.SelectedItem.Key) - 3))
'
'        With rstPadraoLancamento
'               If .RecordCount > 0 Then .MoveFirst
'               .Find Criterio
'               If Not .EOF Then SToLoad
'        End With
'End Sub
'
'Private Sub SToReport()
'          S_Reports "Lis_TabelaDescricao.rpt", "Tabela_Descricao", cOpcaoDireta, IIf(Trim(txtIDPadraoLancamento.Text) = vbNullString, 0, txtIDPadraoLancamento.Text)
'          S_EndOFMessage
'End Sub
'
'Private Sub SToExit()
'          Unload Me
'End Sub
'
'Private Sub SListViewDescricao()
'        S_Message "Cria o cabecalho..."
'                    With ListViewPadraoLancamento
'                           .ColumnHeaders.Clear
'                           .ListItems.Clear
'                           .ColumnHeaders.Add , , "ID", 0
'                           .ColumnHeaders.Add , , "Descricao", 4900, lvwColumnLeft
'                           .ColumnHeaders.Add , , "Tipo", 1000, lvwColumnLeft
'                     End With
'
'        S_Message "Carga de registro..."
'                     With rstPadraoLancamento
'                            If .RecordCount > 0 Then
'                               .MoveLast
'                               .MoveFirst
'                               Do While Not .EOF
'                                           Set LiDescricaoID = ListViewPadraoLancamento.ListItems.Add(, "ID" & Str(!ID_Lancamento), !ID_Lancamento)
'                                           LiDescricaoID.SubItems(1) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
'                                           LiDescricaoID.SubItems(2) = IIf(!FlagTipo, "Crédito", "Débito")
'
'                                           .MoveNext
'                                Loop
'                            End If
'                   End With
'
'        S_ListViewColor Me, ListViewPadraoLancamento, PictureBg
'        S_EndOFMessage
'End Sub
'
'Private Sub SToFirstRegister()
'         If F_MoveRegister(rstPadraoLancamento, MOVE_FIRST, Me) Then SToLoad
'        SToLoad
'End Sub
'
'Private Sub SToPreviousRegister()
'         If F_MoveRegister(rstPadraoLancamento, MOVE_PREVIOUS, Me) Then SToLoad
'        SToLoad
'End Sub
'
'Private Sub SToNextRegister()
'         If F_MoveRegister(rstPadraoLancamento, MOVE_NEXT, Me) Then SToLoad
'        SToLoad
'End Sub
'
'Private Sub SToLastRegister()
'         If F_MoveRegister(rstPadraoLancamento, MOVE_LAST, Me) Then SToLoad
'        SToLoad
'End Sub
'
'Private Sub SToSearch()
'        pToSearchGenerality(1) = "Busca_TabelaDescricao"
'        pToSearchGenerality(2) = Me.Name
'        pToSearchGenerality(3) = "Descricao"
'        pToSearchGenerality(4) = txtDescricao.Text
'        pToSearchGenerality(5) = "0"
'
'        ToolsSearchSimples.Show
'        S_EndOFMessage
'End Sub
'
'Private Sub SToExclude()
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToExclude
'        End If
'
'        If Trim(txtIDPadraoLancamento.Text) = vbNullString Then
'           S_ErroBox "Sem Descricao ativa...", "Para poder excluir é necessário que a Descricao esta ativa em tela.", "Exclusão cancelada..."
'           GoTo GoSToExcluse
'        End If
'
'        If MsgBox("Deseja realmente Excluir esta Padrão de Lançamento ?", _
'                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                      "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
'
'        S_Message "Excluindo registro..."
'                        If F_ExcludeRegister("Tabela_Descricao", txtIDPadraoLancamento.Text, "Descricao") Then
'                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
'                        Else
'                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
'                        End If
'                        SOpenTable SqlViewDescricao, True
'                        SToNew
'                        SListViewDescricao
'
'GoSToExcluse:
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToExclude:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToExclude", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SToSave()
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToSave
'        End If
'
'        S_Message "Consistindo  dados para gravação..."
'                    If Not FPadraoLancamento("Descricao") Then Exit Sub
'
'        S_Message "Gravando..."
'                    With rstPadraoLancamento
'                           If Trim(txtIDPadraoLancamento.Text) = vbNullString Then
'                               .AddNew
'                           Else
'                                If .RecordCount > 0 Then .MoveFirst
'                                .Find "ID_Lancamento=" & txtIDPadraoLancamento.Text
'                                If Not rstPadraoLancamento.EOF Then
'                                   If MsgBox("Descricao já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
'                                Else
'                                    .AddNew
'                                End If
'                            End If
'
'                            !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
'                            !FlagTipo = OptionPadraoLancamento(0).Value
'                            If IsNull(!DataCadastro) Then !DataCadastro = Date
'                            .Update
'
'                            SPosicionamento
'                   End With
'
'        SListViewDescricao
'
'        Let lSave = False: S_Buttom "IO", lSave, Me
'
'GoSToSave:
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToSave:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToSave", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SToNew()
'        Dim Controles As Control
'
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToNew
'        End If
'
'        S_Message "Limpando campos para novas entradas..."
'                        For Each Controles In Me.Controls
'                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
'                        Next
'                        txtDescricao.SetFocus
'
'        Let lSave = False: S_Buttom "IO", lSave, Me
'        Let pRecordCountActual = rstPadraoLancamento.RecordCount
'        S_ShotCutKey IniToShowBarOfShortcut, rstPadraoLancamento.AbsolutePosition, rstPadraoLancamento.RecordCount, Me
'
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToNew:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToNew", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SToLoad()
'           If IniToEnvironmentTratamentoDeErros Then
'              'on error GoTo 0
'           Else
'               'on error GoTo errGoSToLoad
'           End If
'
'        SToNew
'
'        With rstPadraoLancamento
'               If .BOF Then GoTo GoSToLoad
'               If .EOF Then GoTo GoSToLoad
'
'               S_Message "Carregando do informação do banco de dados..."
'                               txtIDPadraoLancamento.Text = !ID_Lancamento
'                               If Not IsNull(!Descricao) Then txtDescricao.Text = !Descricao
'                               If !FlagTipo Then
'                                  OptionPadraoLancamento(0).Value = True
'                               Else
'                                  OptionPadraoLancamento(1).Value = True
'                               End If
'
'                               S_ShotCutKey IniToShowBarOfShortcut, .AbsolutePosition, .RecordCount, Me
'        End With
'
'GoSToLoad:
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToLoad:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Function FPadraoLancamento(Aba As String)
'        Dim Flag As Boolean
'        Let Flag = True
'
'        S_Message "Consistencia dos dados..."
'        Select Case Aba
'               Case "Descricao"
'                    If Trim(txtDescricao.Text) = vbNullString Then
'                       S_ErroBox "Campo em branco...", _
'                                   "O Campo Descricao não pode ficar vazio.  É um campo chave de busca e diferenciador de registro. Seu preechimento é obrigatório.", _
'                                   "Validação de Campo - Descricao"
'                       Flag = False
'                    End If
'        End Select
'
'        If Not Flag Then
'           Select Case Aba
'                  Case "Descricao": txtDescricao.SetFocus
'           End Select
'        End If
'
'        FPadraoLancamento = Flag
'        S_EndOFMessage
'End Function
'
'Private Sub Form_KeyPress(KeyAscii As Integer)
'        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
'        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
'        Let lSave = True
'End Sub
'
'Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
'        If IniRegisterSuportShortcutKey Then
'           Select Case KeyCode
'                  Case vbKeyF4: SToReport
'                  'Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch
'                  Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
'                  Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
'                  Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew
'                  Case vbKeyEscape: SToExit
'                  Case vbKeyControl
'                          Let CountControl = CountControl + 1
'                          Select Case CountControl
'                                    Case 0: txtDescricao.SetFocus
'                                    Case 1: ListViewPadraoLancamento.SetFocus
'                                    Case Else
'                                           Let CountControl = 0
'                                           txtDescricao.SetFocus
'                          End Select
'           End Select
'        End If
'End Sub
'
'Private Sub Form_Load()
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoForm_Load
'        End If
'
'        S_Message "Acionando Janela de produtos em Promoção..."
'                    S_CenterFormsSon HBSLoc, Me, 800
'                    If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'                    Show
'
'        S_Message "Verificando se existe arquivo..."
'                    If Not F_ResearchTables("Tabela_PadraoLancamento") Then GoTo GoForm_Load
'
'        S_Message "Estabelecendo Senteça de conexão..."
'                    Let SqlViewDescricao = "Select * " & _
'                                               "From Tabela_PadraoLancamento " & _
'                                               "Where ((Tabela_PadraoLancamento.FlagExclusao)=False) " & _
'                                               "Order By Tabela_PadraoLancamento.Descricao"
'                    SOpenTable SqlViewDescricao, False
'
'        S_Message "Configuraçao local..."
'                    Let lSave = False: S_Buttom "IO", lSave, Me
'                    Let CountControl = 1
'                    S_ShotCutKey IniToShowBarOfShortcut, rstPadraoLancamento.AbsolutePosition, rstPadraoLancamento.RecordCount, Me
'                    Let pRecordCountActual = rstPadraoLancamento.RecordCount
'                    SListViewDescricao
'
'        S_Message "Posicionamento de registro..."
'                    SPosicionamento
'                    With rstPadraoLancamento
'                           If Not .BOF Or Not .EOF Then
'                              If IniPositioningFirstRegister Then
'                                 If .RecordCount > 0 Then .MoveFirst: SToLoad
'                              ElseIf IniPositioningLastRegister Then
'                                      If .RecordCount > 0 Then .MoveLast: SToLoad
'                              Else
'                                 SToNew
'                              End If
'                          End If
'                   End With
'
'        S_EndOFMessage
'        Exit Sub
'
'GoForm_Load:
'                S_ErroBox "Cadatros de Produtos não existe...", "O Cadastro de Produtos em Promoção não existe no banco de dados atual...", "Verificação de Tabelas..."
'                S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                Exit Sub
'
'errGoForm_Load:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'        'on error Resume Next
'
'        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
'
'        If IniRegisterRecordAny And lSave Then SToSave
'
'        If lResearchTables Then
'            rstPadraoLancamento.Close
'            Set rstPadraoLancamento = Nothing
'        End If
'
'        If IniActionStartWindows Then
'           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
'        End If
'End Sub
'
'Private Sub ListViewPadraoLancamento_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
'        S_SortKeyListView ListViewPadraoLancamento, ColumnHeader.Index - 1
'End Sub
'
'Private Sub ListViewPadraoLancamento_DblClick()
'        SViewPadraoLancamento
'End Sub
'
'Private Sub ListViewPadraoLancamento_KeyPress(KeyAscii As Integer)
'         If KeyAscii = vbKeyReturn Then SViewPadraoLancamento
'End Sub
'
'Private Sub OptionPadraoLancamento_KeyPress(Index As Integer, KeyAscii As Integer)
'                If KeyAscii = vbKeyReturn Then
'                   If IniRegisterFieldLast Then SToSave
'                End If
'End Sub
'
'Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
'        Select Case Button.Key
'               Case "keyExit": SToExit
'               Case "keyNew": SToNew
'               Case "keySave": SToSave
'               Case "keyExclude": SToExclude
'               Case "keySearch": SToSearch
'               Case "keyReport": SToReport
'               Case "keyLast": SToLastRegister
'               Case "keyNext": SToNextRegister
'               Case "keyPrevious": SToPreviousRegister
'               Case "keyFirst": SToFirstRegister
'        End Select
'End Sub
'
'Private Sub txtAutomatico_Change()
'        S_Message "Ativando auto busca pelo ID do Descricao..."
'                    If Trim(txtAutomatico.Text) <> vbNullString Then
'                        With rstPadraoLancamento
'                               If .RecordCount > 0 Then .MoveFirst
'                               .Find "ID_Descricao=" & txtAutomatico.Text
'                               If Not .EOF Then SToLoad
'                        End With
'                    End If
'
'        S_EndOFMessage
'End Sub
'
'Private Sub txtDescricao_Change()
'        Me.Caption = "Tabela de Descricao: " & txtDescricao.Text
'        Let lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtDescricao_GotFocus()
'        txtDescricao.SelLength = txtDescricao.MaxLength
'        txtDescricao.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            If FPadraoLancamento("Descricao") Then
'               With rstPadraoLancamento
'                      If .RecordCount > 0 Then .MoveFirst
'                      .Find "Descricao='" & txtDescricao.Text & "'"
'                      If Not .EOF Then SToLoad
'               End With
'               OptionPadraoLancamento(0).SetFocus
'            End If
'        End If
'End Sub
'
'Private Sub txtDescricao_LostFocus()
'        txtDescricao.BackColor = IniColorLostFocus
'End Sub
'
