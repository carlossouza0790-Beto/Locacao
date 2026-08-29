VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form TabelaFaixaDesconto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Faixas de Desconto"
   ClientHeight    =   5100
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9735
   Icon            =   "Tabela_FaixaDesconto.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   5100
   ScaleWidth      =   9735
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0000FF00&
      Height          =   375
      Left            =   8280
      ScaleHeight     =   315
      ScaleWidth      =   915
      TabIndex        =   12
      Top             =   1440
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame Frame1 
      Height          =   3855
      Left            =   0
      TabIndex        =   1
      Top             =   840
      Width           =   9735
      Begin VB.TextBox txtAte 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   3240
         MaxLength       =   12
         TabIndex        =   10
         Top             =   480
         Width           =   1575
      End
      Begin VB.TextBox txtDesconto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   4920
         MaxLength       =   20
         TabIndex        =   8
         Top             =   480
         Width           =   3015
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
         TabIndex        =   6
         Top             =   2280
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtDe 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1560
         MaxLength       =   12
         TabIndex        =   0
         Top             =   480
         Width           =   1575
      End
      Begin VB.TextBox txtIDFaixaDesconto 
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
         Top             =   1680
         Visible         =   0   'False
         Width           =   1095
      End
      Begin MSComctlLib.ListView ListViewFaixaDesconto 
         Height          =   2895
         Left            =   1560
         TabIndex        =   2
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
         Caption         =   "Até"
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
         Index           =   2
         Left            =   3240
         TabIndex        =   11
         ToolTipText     =   "Descrição por extenso da FaixaDesconto..."
         Top             =   240
         Width           =   360
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Desconto de"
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
         Left            =   4920
         TabIndex        =   9
         ToolTipText     =   "Descrição por extenso da Faixa de Desconto..."
         Top             =   240
         Width           =   1335
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "Tabela_FaixaDesconto.frx":030A
         Top             =   240
         Width           =   480
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "De"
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
         TabIndex        =   4
         ToolTipText     =   "Descrição por extenso da FaixaDesconto..."
         Top             =   240
         Width           =   315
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
            Picture         =   "Tabela_FaixaDesconto.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FaixaDesconto.frx":0A68
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FaixaDesconto.frx":6D10
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FaixaDesconto.frx":7164
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FaixaDesconto.frx":92A0
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FaixaDesconto.frx":9B7C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FaixaDesconto.frx":9FD0
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FaixaDesconto.frx":A424
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FaixaDesconto.frx":A878
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FaixaDesconto.frx":ACCC
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   9735
      _ExtentX        =   17171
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
            Caption         =   "Primeira"
            Key             =   "keyFirst"
            Object.ToolTipText     =   "Navega para a primeira Faixa de Desconto.   [Page Up]"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPreviuos"
            Object.ToolTipText     =   "Navega para a Faixa de Desconto anterior.  [Home]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próxima"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para a próxima Faixa de Desconto.  [End]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Última"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para o última Faixa de Desconto.  [Page Down]"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem das Faixas de Desconto.  [F4]"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nas Faixas de Desconto.  [F5]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir uma Faixa de Desconto.   [F6]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar uma Faixa de Desconto.  [F7]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para uma nova Faixa de Desconto.  [F8]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair da (Tabela) Faixa de Desconto.  [ESC]"
            ImageIndex      =   1
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   7
      Top             =   4725
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_FaixaDesconto.frx":108F0
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nas Faixas de Desconto.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_FaixaDesconto.frx":111CC
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir uma Faixa de Desconto.  [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_FaixaDesconto.frx":13308
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar uma Faixa de Desconto.  [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_FaixaDesconto.frx":1375C
            Text            =   "F8_Incluir"
            TextSave        =   "F8_Incluir"
            Object.ToolTipText     =   "Limpar os campos para uma nova Faixa de Desconto.  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Tabela_FaixaDesconto.frx":19A04
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair da (Tabela) Faixas de Desconto.  [ESC]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   3528
            MinWidth        =   3528
            Picture         =   "Tabela_FaixaDesconto.frx":19E58
            Object.ToolTipText     =   "Faixa de Desconto atual. / Quantidade de Faixas de Desconto."
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "TabelaFaixaDesconto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'Dim rstFaixaDesconto As New ADODB.Recordset
'Dim SqlViewFaixaDesconto As String
'
'Dim lSave As Boolean
'Dim lResearchTables As Boolean
'Dim pRecordCountActual
'Dim LiFaixaDescontoID As ListItem
'Dim CountControl As Integer
'
'Private Sub SToReport()
'          S_Reports "Lis_TabelaFaixaDesconto.rpt", "Tabela_FaixaDesconto", cOpcaoDireta, IIf(Trim(txtIDFaixaDesconto.Text) = vbNullString, 0, txtIDFaixaDesconto.Text)
'          S_EndOFMessage
'End Sub
'
'Private Sub SOpenTable(argView As String, argFlag As Boolean)
'          If argFlag Then rstFaixaDesconto.Close
'          Set rstFaixaDesconto = CreateObject("ADODB.RecordSet")
'          Set rstFaixaDesconto.ActiveConnection = CnnConexao
'          rstFaixaDesconto.Open argView, , adOpenKeyset, adCmdTable
'End Sub
'
'Private Sub SViewFaixaDesconto()
'        Dim Criterio As String
'
'        Let Criterio = "ID_FaixaDesconto=" & Trim(Mid((ListViewFaixaDesconto.SelectedItem.Key), 4, Len(ListViewFaixaDesconto.SelectedItem.Key) - 3))
'
'        With rstFaixaDesconto
'               If .RecordCount > 0 Then .MoveFirst
'               .Find Criterio
'               If Not .EOF Then SToLoad
'        End With
'End Sub
'
'Private Sub SToExit()
'          Unload Me
'End Sub
'
'Private Sub SListViewFaixaDesconto()
'        S_Message "Cria o cabecalho..."
'                    With ListViewFaixaDesconto
'                           .ColumnHeaders.Clear
'                           .ListItems.Clear
'                           .ColumnHeaders.Add , , "ID", 0
'                           .ColumnHeaders.Add , , "De", 2000, lvwColumnRight
'                           .ColumnHeaders.Add , , "Até", 2000, lvwColumnRight
'                           .ColumnHeaders.Add , , "Desconto de", 2000, lvwColumnLeft
'                     End With
'
'        S_Message "Carga de registro..."
'                     With rstFaixaDesconto
'                            If .RecordCount > 0 Then
'                               .MoveLast
'                               .MoveFirst
'                               Do While Not .EOF
'                                           Set LiFaixaDescontoID = ListViewFaixaDesconto.ListItems.Add(, "ID" & Str(!ID_FaixaDesconto), !ID_FaixaDesconto)
'                                           LiFaixaDescontoID.SubItems(1) = Format(IIf(IsNull(!De), 0, !De), cMaskCurrency)
'                                           LiFaixaDescontoID.SubItems(2) = Format(IIf(IsNull(!Ate), 0, !Ate), cMaskCurrency)
'                                           LiFaixaDescontoID.SubItems(3) = (IIf(IsNull(!Desconto), vbNullString, !Desconto))
'
'                                           .MoveNext
'                                Loop
'                            End If
'                   End With
'
'        S_ListViewColor Me, ListViewFaixaDesconto, PictureBg
'        S_EndOFMessage
'End Sub
'
'Private Sub SToFirstRegister()
'         if F_MoveRegister( rstFaixaDesconto, MOVE_FIRST, Me
'        SToLoad
'End Sub
'
'Private Sub SToPreviousRegister()
'         if F_MoveRegister( rstFaixaDesconto, MOVE_PREVIOUS, Me
'        SToLoad
'End Sub
'
'Private Sub SToNextRegister()
'         if F_MoveRegister( rstFaixaDesconto, MOVE_NEXT, Me
'        SToLoad
'End Sub
'
'Private Sub SToLastRegister()
'         if F_MoveRegister( rstFaixaDesconto, MOVE_LAST, Me
'        SToLoad
'End Sub
'
'Private Sub SToSearch()
'        pToSearchGenerality(1) = "Busca_TabelaFaixaDesconto"
'        pToSearchGenerality(2) = Me.Name
'        pToSearchGenerality(3) = "FaixaDesconto"
'        pToSearchGenerality(4) = txtDe.Text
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
'        If Trim(txtIDFaixaDesconto.Text) = vbNullString Then
'           S_ErroBox "Sem FaixaDesconto ativa...", "Para poder excluir é necessário que a FaixaDesconto esta ativa em tela.", "Exclusão cancelada..."
'           GoTo GoSToExcluse
'        End If
'
'        If MsgBox("Deseja realmente Excluir esta Condições de Pagamento ?", _
'                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                      "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
'
'        S_Message "Excluindo registro..."
'                        If F_ExcludeRegister("Tabela_FaixaDesconto", txtIDFaixaDesconto.Text, "FaixaDesconto") Then
'                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
'                           SOpenTable SqlViewFaixaDesconto, True
'                           SToNew
'                        Else
'                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
'                        End If
'                        SListViewFaixaDesconto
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
'                    If Not FFaixaDesconto("Descricao") Then Exit Sub
'
'        S_Message "Gravando..."
'                    With rstFaixaDesconto
'                           If Trim(txtIDFaixaDesconto.Text) = vbNullString Then
'                               .AddNew
'                           Else
'                                .Find "ID_FaixaDesconto=" & txtIDFaixaDesconto.Text, , adSearchBackward
'                                If Not rstFaixaDesconto.EOF Then
'                                   If MsgBox("FaixaDesconto já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
'                                Else
'                                    .AddNew
'                                End If
'                            End If
'
'                            !De = IIf(Trim(txtDe.Text) = vbNullString, Null, txtDe.Text)
'                            !Ate = IIf(Trim(txtAte.Text) = vbNullString, Null, txtAte.Text)
'                            !Desconto = IIf(Trim(txtDesconto.Text) = vbNullString, 0, txtDesconto.Text)
'                            If IsNull(!DataCadastro) Then !DataCadastro = Date
'                            .Update
'
'                            If IniPositioningFirstRegister Then
'                               If .RecordCount > 0 Then .MoveFirst: SToLoad
'                            ElseIf IniPositioningLastRegister Then
'                                   If .RecordCount > 0 Then .MoveLast: SToLoad
'                            Else
'                               SToNew
'                            End If
'                   End With
'
'        SListViewFaixaDesconto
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
'                        txtDe.SetFocus
'
'        Let lSave = False: S_Buttom "IO", lSave, Me
'        Let pRecordCountActual = rstFaixaDesconto.RecordCount
'        S_ShotCutKey IniToShowBarOfShortcut, rstFaixaDesconto.AbsolutePosition, rstFaixaDesconto.RecordCount, Me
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
'        With rstFaixaDesconto
'               If .BOF Then GoTo GoSToLoad
'               If .EOF Then GoTo GoSToLoad
'
'               S_Message "Carregando do informação do banco de dados..."
'                               txtIDFaixaDesconto.Text = !ID_FaixaDesconto
'                               If Not IsNull(!De) Then txtDe.Text = !De
'                               If Not IsNull(!Ate) Then txtAte.Text = !Ate
'                               If Not IsNull(!Desconto) Then txtDesconto.Text = !Desconto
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
'Private Function FFaixaDesconto(Aba As String)
'        Dim Flag As Boolean
'        Let Flag = True
'
'        S_Message "Consistencia dos dados..."
'        Select Case Aba
'               Case "De"
'                    If Trim(txtDe.Text) = vbNullString Then
'                       S_ErroBox "Campo em branco...", _
'                                   "O Campo <<DE>> não pode ficar vazio.", _
'                                   "Validação de Campo - Faixa de Desconto"
'                       Flag = False
'                    Else
'                       txtDe.Text = Format(txtDe.Text, cMaskCurrency)
'                    End If
'               Case "Ate"
'                    If Trim(txtAte.Text) = vbNullString Then
'                       S_ErroBox "Campo em branco...", _
'                                   "O Campo <<Até>> não pode ficar vazio.", _
'                                   "Validação de Campo - Faixa de Desconto"
'                       Flag = False
'                    Else
'                       txtAte.Text = Format(txtAte.Text, cMaskCurrency)
'                    End If
'               Case "Descricao"
'                    If Trim(txtDesconto.Text) = vbNullString Then
'                       S_ErroBox "Campo em branco...", _
'                                   "O Campo Desconto não pode ficar vazio.", _
'                                   "Validação de Campo - FaixaDesconto"
'                       Flag = False
'                    End If
'        End Select
'
'        If Not Flag Then
'           Select Case Aba
'                  Case "De": txtDe.SetFocus
'                  Case "Ate": txtAte.SetFocus
'                  Case "Desconto": txtDesconto.SetFocus
'           End Select
'        End If
'
'        FFaixaDesconto = Flag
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
'                  Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch
'                  Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
'                  Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
'                  Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew
'                  Case vbKeyHome: If Shift = 1 Then SToNextRegister
'                  Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
'                  Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
'                  Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
'                  Case vbKeyEscape: SToExit
'                  Case vbKeyControl
'                          Let CountControl = CountControl + 1
'                          Select Case CountControl
'                                    Case 0: txtDe.SetFocus
'                                    Case 1: ListViewFaixaDesconto.SetFocus
'                                    Case Else
'                                           Let CountControl = 0
'                                           txtDe.SetFocus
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
'        S_Message "Acionando Janela da Tabela de FaixaDesconto..."
'                    S_CenterFormsSon HBSLoc, TabelaFaixaDesconto, 800
'                    If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'                    Show
'
'        S_Message "Verificando se existe arquivo..."
'                    lResearchTables = F_ResearchTables("Tabela_FaixaDesconto")
'                    If Not lResearchTables Then
'                       S_ErroBox "Tabela não existe...", "A tabela FaixaDesconto não existe no banco de dados atual...", "Verificação de Tabelas..."
'                       S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, lResearchTables
'                       Exit Sub
'                    End If
'
'        S_Message "Estabelecendo Senteça de conexão..."
'                    Let SqlViewFaixaDesconto = "Select * " & _
'                                               "From Tabela_FaixaDesconto " & _
'                                               "Where ((Tabela_FaixaDesconto.FlagExclusao)=False) "
'                    SOpenTable SqlViewFaixaDesconto, False
'
'        S_Message "Configuraçao local..."
'                    Let lSave = False: S_Buttom "IO", lSave, Me
'                    Let CountControl = 1
'                    S_ShotCutKey IniToShowShortcutKeyboardKeys, rstFaixaDesconto.AbsolutePosition, rstFaixaDesconto.RecordCount, Me
'                    Let pRecordCountActual = rstFaixaDesconto.RecordCount
'                    SListViewFaixaDesconto
'
'        S_Message "Posicionamento de registro..."
'                    With rstFaixaDesconto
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
'            rstFaixaDesconto.Close
'            Set rstFaixaDesconto = Nothing
'        End If
'
'        If IniActionStartWindows Then
'           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
'        End If
'End Sub
'
'Private Sub ListViewFaixaDesconto_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
'        S_SortKeyListView ListViewFaixaDesconto, ColumnHeader.Index - 1
'End Sub
'
'Private Sub ListViewFaixaDesconto_DblClick()
'        SViewFaixaDesconto
'End Sub
'
'Private Sub ListViewFaixaDesconto_KeyPress(KeyAscii As Integer)
'         If KeyAscii = vbKeyReturn Then SViewFaixaDesconto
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
'        S_Message "Ativando auto busca pelo ID do FaixaDesconto..."
'                    If Trim(txtAutomatico.Text) <> vbNullString Then
'                        With rstFaixaDesconto
'                               If .RecordCount > 0 Then .MoveFirst
'                               .Find "ID_FaixaDesconto=" & txtAutomatico.Text
'                               If Not .EOF Then SToLoad
'                        End With
'                    End If
'
'        S_EndOFMessage
'End Sub
'
'Private Sub txtDe_Change()
'        Let lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtDe_GotFocus()
'        txtDe.SelLength = txtDe.MaxLength
'        txtDe.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtDe_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            If FFaixaDesconto("De") Then txtAte.SetFocus
'        End If
'End Sub
'
'Private Sub txtDe_LostFocus()
'        txtDe.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtAte_Change()
'          Let lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtAte_GotFocus()
'          txtAte.SelLength = txtAte.MaxLength
'          txtAte.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtAte_KeyPress(KeyAscii As Integer)
'          If KeyAscii = vbKeyReturn Then
'             If FFaixaDesconto("Ate") Then txtDesconto.SetFocus
'          End If
'End Sub
'
'Private Sub txtAte_LostFocus()
'          txtAte.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtDesconto_Change()
'          Let lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtDesconto_GotFocus()
'          txtDesconto.SelLength = txtDesconto.MaxLength
'          txtDesconto.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtDesconto_KeyPress(KeyAscii As Integer)
'          If KeyAscii = vbKeyReturn Then
'             If FFaixaDesconto("Desconto") Then
'                If IniRegisterFieldLast Then SToSave
'             End If
'          End If
'End Sub
'
'Private Sub txtDesconto_LostFocus()
'          txtDesconto.BackColor = IniColorLostFocus
'End Sub
