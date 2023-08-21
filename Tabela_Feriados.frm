VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form TabelaFeriados 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Feriados."
   ClientHeight    =   4860
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9765
   Icon            =   "Tabela_Feriados.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   4860
   ScaleWidth      =   9765
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0000FF00&
      Height          =   375
      Left            =   1920
      ScaleHeight     =   315
      ScaleWidth      =   915
      TabIndex        =   11
      Top             =   3240
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   3615
      Left            =   0
      TabIndex        =   3
      Top             =   840
      Width           =   9735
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
         TabIndex        =   10
         Top             =   2400
         Visible         =   0   'False
         Width           =   735
      End
      Begin MSComctlLib.ListView ListViewFeriado 
         Height          =   3375
         Left            =   4800
         TabIndex        =   8
         Top             =   160
         Width           =   4862
         _ExtentX        =   8573
         _ExtentY        =   5953
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   14737632
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   0
      End
      Begin VB.TextBox txtDescricao 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   120
         MaxLength       =   50
         TabIndex        =   1
         Top             =   1080
         Width           =   4215
      End
      Begin VB.TextBox txtDiaMes 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   120
         MaxLength       =   5
         TabIndex        =   0
         Top             =   480
         Width           =   1095
      End
      Begin VB.CheckBox cheFeriado 
         Caption         =   "Avisar  que a data atual é feriado ?."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   2
         Top             =   1800
         Width           =   3495
      End
      Begin VB.TextBox txtIdFeriado 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1560
         MaxLength       =   5
         TabIndex        =   4
         Top             =   480
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Image Image1 
         Height          =   720
         Left            =   3600
         Picture         =   "Tabela_Feriados.frx":1CCA
         Top             =   240
         Width           =   720
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dia / Mês:"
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
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   1065
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição:"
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
         Index           =   2
         Left            =   120
         TabIndex        =   5
         Top             =   840
         Width           =   975
      End
   End
   Begin MSComctlLib.ImageList imaMenuLocal 
      Left            =   8400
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
            Picture         =   "Tabela_Feriados.frx":3994
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Feriados.frx":3DE8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Feriados.frx":A090
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Feriados.frx":A4E4
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Feriados.frx":C620
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Feriados.frx":CEFC
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Feriados.frx":D350
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Feriados.frx":D7A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Feriados.frx":DBF8
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Feriados.frx":E04C
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   7
      Top             =   4485
      Width           =   9765
      _ExtentX        =   17224
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_Feriados.frx":13C70
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nos Feriados.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_Feriados.frx":1454C
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir um Feriado.  [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_Feriados.frx":16688
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Feriado.   [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_Feriados.frx":16AE4
            Text            =   "F8_Novo"
            TextSave        =   "F8_Novo"
            Object.ToolTipText     =   "Limpar os campos para um novo Feriado.  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Tabela_Feriados.frx":1CD8C
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair da (Tabela) Feriados.  [ESC]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   3528
            MinWidth        =   3528
            Picture         =   "Tabela_Feriados.frx":1D1E0
            Object.ToolTipText     =   "Feriado atual. / Quantidade de Feriados."
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   9765
      _ExtentX        =   17224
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
            Object.ToolTipText     =   "Navega para o primeiro Feriado.  [Page Up]"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPreviuos"
            Object.ToolTipText     =   "Navega para o Feriado anterior.  [Home]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próximo"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para o próximo Feriado.  [End]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Último"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para o último Feriado.  [Page Down]"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem dos Feriado. [F4]."
            ImageIndex      =   10
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nos Feriados.  [F5]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir o Feriado.  [F6]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar o Feriado.  [F7]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para um novo Feriado.  [F8]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair da (Tabela) de Feriados.  [ESC]"
            ImageIndex      =   1
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "TabelaFeriados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'Dim rstFeriado As New adodb.Recordset
'
'Dim SqlViewFeriado As String
'
'Dim lSave As Boolean
'Dim lResearchTables As Boolean
'Dim pRecordCountActual
'Dim LiFeriadoID As ListItem
'
'Private Sub SOpenTable(argView As String, argFlag As Boolean)
'          If argFlag Then rstFeriado.Close
'          Set rstFeriado = CreateObject("ADODB.RecordSet")
'          Set rstFeriado.ActiveConnection = CnnConexao
'          rstFeriado.Open argView, , adOpenKeyset, adCmdTable
'End Sub
'
'Private Sub SToExit()
'         Unload Me
'End Sub
'
'Private Sub SListViewFeriado()
'        Dim CountForBar As Integer
'
'        S_Message "Cria o cabecalho..."
'                        With ListViewFeriado
'                               .ColumnHeaders.Clear
'                               .ListItems.Clear
'                               .ColumnHeaders.Add , , "ID", 0
'                               .ColumnHeaders.Add , , "Dia/Mês", 800, lvwColumnLeft
'                               .ColumnHeaders.Add , , "Feriado", 2600, lvwColumnLeft
'                               .ColumnHeaders.Add , , "Aviso", 1300, lvwColumnLeft
'                         End With
'
'        With rstFeriado
'               If .RecordCount = 0 Then Exit Sub
'
'               S_Message "Carga de registro..."
'                                If .RecordCount > 0 Then .MoveFirst
'                                Do While Not .EOF
'                                            Let CountForBar = CountForBar + 1
'                                            Set LiFeriadoID = ListViewFeriado.ListItems.Add(, "ID" & Str(rstFeriado!ID_Feriado), rstFeriado!ID_Feriado)
'                                            LiFeriadoID.SubItems(1) = IIf(IsNull(!DiaMes), vbNullString, !DiaMes)
'                                            LiFeriadoID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
'                                            LiFeriadoID.SubItems(3) = IIf(!Avisar, "Avisar", "Não Avisar")
'
'                                            .MoveNext
'                                Loop
'        End With
'
'        S_ListViewColor Me, ListViewFeriado, PictureBg
'        S_EndOFMessage
'End Sub
'
'Private Sub SToFirstRegister()
'         if F_MoveRegister( rstFeriado, MOVE_FIRST, Me
'        SToLoad
'End Sub
'
'Private Sub SToPreviousRegister()
'         if F_MoveRegister( rstFeriado, MOVE_PREVIOUS, Me
'        SToLoad
'End Sub
'
'Private Sub SToNextRegister()
'         if F_MoveRegister( rstFeriado, MOVE_NEXT, Me
'        SToLoad
'End Sub
'
'Private Sub SToLastRegister()
'         if F_MoveRegister( rstFeriado, MOVE_LAST, Me
'        SToLoad
'End Sub
'
'Private Sub SToReport()
'          S_Reports "Lis_TabelaFeriados.rpt", "Tabela_Feriados", cOpcaoDireta, IIf(Trim(txtIdFeriado.Text) = vbNullString, 0, txtIdFeriado.Text)
'          S_EndOFMessage
'End Sub
'
'Private Sub SToSearch()
'        pToSearchGenerality(1) = "Busca_TabelaFeriados"
'        pToSearchGenerality(2) = Me.Name
'        pToSearchGenerality(3) = "Feriados"
'        pToSearchGenerality(4) = txtDescricao.Text
'        pToSearchGenerality(5) = 0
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
'        If Trim(txtIdFeriado.Text) = vbNullString Then
'           S_ErroBox "Sem Feriado ativa...", _
'                         "Para poder excluir é necessário que a Feriado esta ativa em tela.", _
'                         "Exclusão cancelada..."
'           GoTo GoSToExcluse
'        End If
'
'        If MsgBox("Deseja realmente Excluir esta Feriado ?", _
'                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                      "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
'
'        S_Message "Excluindo registro..."
'                        If F_ExcludeRegister("Tabela_Feriados", txtIdFeriado.Text, "Feriado") Then
'                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
'                        Else
'                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
'                        End If
'                        SOpenTable SqlViewFeriado, True
'                        SToNew
'                        SListViewFeriado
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
'                        If Not FFeriado("Feriado") Then GoTo GoSToSave
'
'        S_Message "Gravando..."
'                        With rstFeriado
'                               If Trim(txtIdFeriado.Text) = vbNullString Then
'                                  .AddNew
'                               Else
'                                    If .RecordCount > 0 Then .MoveFirst
'                                    .Find "ID_Feriado=" & txtIdFeriado.Text
'                                    If Not .EOF Then
'                                       If MsgBox("Feriado já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
'                                    Else
'                                        .AddNew
'                                    End If
'                               End If
'
'                               !DiaMes = IIf(Trim(txtDiaMes.Text) = vbNullString, Null, txtDiaMes.Text)
'                               !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
'                               !Avisar = IIf(cheFeriado.Value = 1, True, False)
'                               If IsNull(!DataCadastro) Then !DataCadastro = Date
'
'                               .Update
'
'                               If IniPositioningFirstRegister Then
'                                  If .RecordCount > 0 Then .MoveFirst: SToLoad
'                               ElseIf IniPositioningLastRegister Then
'                                       If .RecordCount > 0 Then .MoveLast: SToLoad
'                               Else
'                                   SToNew
'                               End If
'                       End With
'
'        SListViewFeriado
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
'                        cheFeriado.Value = 0
'
'        txtDiaMes.SetFocus
'
'        Let lSave = False: S_Buttom "IO", lSave, Me
'        Let pRecordCountActual = rstFeriado.RecordCount
'        S_ShotCutKey IniToShowBarOfShortcut, rstFeriado.AbsolutePosition, rstFeriado.RecordCount, Me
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
'        With rstFeriado
'               If rstFeriado.BOF Then GoTo GoSToLoad
'               If rstFeriado.EOF Then GoTo GoSToLoad
'
'                S_Message "Carregando do informação do banco de dados..."
'                            txtIdFeriado.Text = rstFeriado!ID_Feriado
'                            If Not IsNull(!DiaMes) Then txtDiaMes.Text = !DiaMes
'                            If Not IsNull(!Descricao) Then txtDescricao.Text = !Descricao
'                            cheFeriado.Value = IIf(!Avisar, 1, 0)
'
'                            S_ShotCutKey IniToShowBarOfShortcut, .AbsolutePosition, .RecordCount, Me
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
'Private Function FFeriado(aField As String)
'        Dim Flag As Boolean
'        Dim xDia As Integer
'        Dim xMes As Integer
'
'        Let Flag = True
'
'        Select Case aField
'               Case "DiaMes"
'                    Let xDia = Val(Mid(txtDiaMes.Text, 1, InStr(1, txtDiaMes.Text, "/")))
'                    Let xMes = Val(Right(txtDiaMes.Text, Len(txtDiaMes.Text) - InStr(1, txtDiaMes.Text, "/")))
'
'                    If xDia < 1 Or xDia > 31 Then
'                       S_ErroBox "Dia fora do padrão...", "O dia informado esta fora do padrão de 01 a 31.", "Validação de Campo - Dia..."
'                       Flag = False
'                    ElseIf xMes < 1 Or xMes > 12 Then
'                           S_ErroBox "Mês fora do padrão...", "O mês informado esta fora do padrão de 01 a 12.", "Validação de Campo - Mês..."
'                           Flag = False
'                    End If
'               Case "Descricao"
'                    If Trim(txtDescricao.Text) = vbNullString Then
'                       S_ErroBox "Campo em branco...", "O Campo que descreve o feriado não pode ficar vazio.", "Validação de Campo - Descrição do feriado"
'                       Flag = False
'                    End If
'        End Select
'
'        If Not Flag Then
'           Select Case aField
'                  Case "Dia": txtDiaMes.SetFocus
'                  Case "Descricao": txtDescricao.SetFocus
'           End Select
'        End If
'
'        FFeriado = Flag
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
'                  Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch
'                  Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
'                  Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
'                  Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew
'                  Case vbKeyEscape: SToExit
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
'        S_Message "Acionando Janela da Tabela de Feriado..."
'                    S_CenterFormsSon HBSLoc, Me, 800
'                    If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'                    Show
'
'        S_Message "Verificando se existe arquivo..."
'                    lResearchTables = F_ResearchTables("Tabela_Feriados")
'                    If Not lResearchTables Then
'                       S_ErroBox "Tabela não existe...", "A tabela Feriado não existe no banco de dados atual...", "Verificação de Tabelas..."
'                       S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, lResearchTables
'                       Exit Sub
'                    End If
'
'        S_Message "Estabelecendo Senteça de conexão..."
'                    Let SqlViewFeriado = "Select * From Tabela_Feriados Where ((Tabela_Feriados.FlagExclusao)=False) Order by Tabela_Feriados.ID_Feriado"
'                    SOpenTable SqlViewFeriado, False
'
'        S_Message "Configuraçao local..."
'                    Let lSave = False: S_Buttom "IO", lSave, Me
'                    S_ShotCutKey IniToShowBarOfShortcut, rstFeriado.AbsolutePosition, rstFeriado.RecordCount, Me
'                    Let pRecordCountActual = rstFeriado.RecordCount
'                    SListViewFeriado
'
'        S_Message "Posicionamento de registro..."
'                    With rstFeriado
'                           If Not .BOF Or Not .EOF Then
'                              If IniPositioningFirstRegister Then
'                                 If .RecordCount > 0 Then .MoveFirst: SToLoad
'                              ElseIf IniPositioningLastRegister Then
'                                      If .RecordCount > 0 Then .MoveLast: SToLoad
'                              Else
'                                 SToNew
'                              End If
'                           End If
'                    End With
'
'        S_EndOFMessage
'        Exit Sub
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
'            rstFeriado.Close
'            Set rstFeriado = Nothing
'        End If
'
'        If IniActionStartWindows Then
'           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
'        End If
'End Sub
'
'Private Sub ListViewFeriado_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
'        S_SortKeyListView ListViewFeriado, ColumnHeader.Index - 1
'End Sub
'
'Private Sub ListViewFeriado_DblClick()
'        Dim Criterio As String
'
'        Let Criterio = "ID_Feriado=" & Trim(Mid((ListViewFeriado.SelectedItem.Key), 4, Len(ListViewFeriado.SelectedItem.Key) - 3))
'
'        If rstFeriado.RecordCount > 0 Then rstFeriado.MoveFirst
'        rstFeriado.Find Criterio
'        If Not rstFeriado.EOF Then SToLoad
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
'               Case "keyPreviuos": SToPreviousRegister
'               Case "keyFirst": SToFirstRegister
'        End Select
'End Sub
'
'Private Sub txtAutomatico_Change()
'        S_Message "Ativando auto busca pelo ID do Status..."
'                    If Trim(txtAutomatico.Text) <> vbNullString Then
'                        With rstFeriado
'                               If .RecordCount > 0 Then .MoveFirst
'                               .Find "ID_Feriado=" & txtAutomatico.Text
'                               If Not .EOF Then SToLoad
'                        End With
'                    End If
'
'        S_EndOFMessage
'End Sub
'
'Private Sub txtDescricao_Change()
'        TabelaFeriados.Caption = "(Tabela) Feriados: " & txtIdFeriado.Text & " - " & txtDescricao.Text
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
'            If FFeriado("Descricao") Then
'               If IniRegisterFieldLast Then
'                  If MsgBox("Deseja efetuar a gravação ?", _
'                                vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                                "Pedido de Gravação...") = vbYes Then SToSave
'               End If
'            End If
'        End If
'End Sub
'
'Private Sub txtDescricao_LostFocus()
'        txtDescricao.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtDiaMes_Change()
'        Let lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtDiaMes_GotFocus()
'        txtDiaMes.SelLength = txtDiaMes.MaxLength
'        txtDiaMes.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtDiaMes_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            If FFeriado("DiaMes") Then
'               If rstFeriado.RecordCount > 0 Then rstFeriado.MoveFirst
'               rstFeriado.Find "DiaMes='" & txtDiaMes.Text & "'"
'               If Not rstFeriado.EOF Then SToLoad
'
'               txtDescricao.SetFocus
'            End If
'        End If
'End Sub
'
'Private Sub txtDiaMes_LostFocus()
'        txtDiaMes.BackColor = IniColorLostFocus
'End Sub
