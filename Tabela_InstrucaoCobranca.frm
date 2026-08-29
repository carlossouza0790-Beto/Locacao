VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form TabelaInstrucaoCobranca 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Instrucões de Cobrança"
   ClientHeight    =   5100
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9660
   Icon            =   "Tabela_InstrucaoCobranca.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   5100
   ScaleWidth      =   9660
   Begin VB.Frame Frame1 
      Height          =   3855
      Left            =   0
      TabIndex        =   2
      Top             =   840
      Width           =   9615
      Begin VB.TextBox txtCodigo 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1560
         MaxLength       =   5
         TabIndex        =   0
         Top             =   480
         Width           =   1335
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
         TabIndex        =   7
         Top             =   2280
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtInstrucaoCobranca 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2880
         MaxLength       =   40
         TabIndex        =   1
         Top             =   480
         Width           =   5055
      End
      Begin VB.TextBox txtIDInstrucaoCobranca 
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
         Top             =   1680
         Visible         =   0   'False
         Width           =   1095
      End
      Begin MSComctlLib.ListView ListViewInstrucaoCobranca 
         Height          =   2895
         Left            =   1560
         TabIndex        =   3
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
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição da Natureza de Operação:"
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
         Index           =   1
         Left            =   3000
         TabIndex        =   9
         ToolTipText     =   "Descrição por extenso da InstrucaoCobranca..."
         Top             =   240
         Width           =   3360
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "Tabela_InstrucaoCobranca.frx":08CA
         Top             =   240
         Width           =   480
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Código"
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
         TabIndex        =   5
         ToolTipText     =   "Descrição por extenso da InstrucaoCobranca..."
         Top             =   240
         Width           =   765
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
            Picture         =   "Tabela_InstrucaoCobranca.frx":1194
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_InstrucaoCobranca.frx":15E8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_InstrucaoCobranca.frx":7890
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_InstrucaoCobranca.frx":7CE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_InstrucaoCobranca.frx":9E20
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_InstrucaoCobranca.frx":A6FC
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_InstrucaoCobranca.frx":AB50
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_InstrucaoCobranca.frx":AFA4
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_InstrucaoCobranca.frx":B3F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_InstrucaoCobranca.frx":B84C
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   810
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   9660
      _ExtentX        =   17039
      _ExtentY        =   1429
      ButtonWidth     =   1640
      ButtonHeight    =   1376
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaMenuLocal"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   13
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Primeira"
            Key             =   "keyFirst"
            Object.ToolTipText     =   "Navega para o primeira Instrução de Cobrança.  [Page Up]"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPreviuos"
            Object.ToolTipText     =   "Navega para a Instrução de Cobrança anterior.  [Home]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próxima"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para a próxima Instrução de Cobrança.  [End]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Última"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para o última Instrução de Cobrança.  [Page Down]"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem das Instruções de Cobrança.  [F4]"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nas Instruções de Cobrança.  [F5]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir uma Instrução de Cobrança.  [F6]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar uma Instrução de Cobrança.  [F7]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para uma nova Instrução de Cobrança.  [F8]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair da (Tabela) Instrução de Cobrança.  [ESC]"
            ImageIndex      =   1
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   8
      Top             =   4725
      Width           =   9660
      _ExtentX        =   17039
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_InstrucaoCobranca.frx":11470
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nos Indicadores de Cobrança.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_InstrucaoCobranca.frx":11D4C
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir um Indicador de Cobrança.  [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_InstrucaoCobranca.frx":13E88
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Indicador de Cobrança.  [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_InstrucaoCobranca.frx":142E4
            Text            =   "F8_Incluir"
            TextSave        =   "F8_Incluir"
            Object.ToolTipText     =   "Limpar os campos para um novo Indicadores de Cobrança.  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Tabela_InstrucaoCobranca.frx":1A58C
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair da (Tabela) Indicadores de Cobrança.  [ESC]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   3528
            MinWidth        =   3528
            Picture         =   "Tabela_InstrucaoCobranca.frx":1A9E0
            Object.ToolTipText     =   "Indicador de Cobrança atual. / Quantidade de Indicadores de Cobrança."
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "TabelaInstrucaoCobranca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'Dim rstInstrucaoCobranca As New adodb.Recordset
'Dim SqlViewInstrucaoCobranca As String
'
'Dim lSave As Boolean
'Dim lResearchTables As Boolean
'Dim pRecordCountActual
'Dim LiInstrucaoCobrancaID As ListItem
'Dim CountControl As Integer
'
'Private Sub SOpenTable(argView As String, argFlag As Boolean)
'          If argFlag Then rstInstrucaoCobranca.Close
'          Set rstInstrucaoCobranca = CreateObject("ADODB.RecordSet")
'          Set rstInstrucaoCobranca.ActiveConnection = CnnConexao
'          rstInstrucaoCobranca.Open argView, , adOpenKeyset, adCmdTable
'End Sub
'
'Private Sub SViewInstrucaoCobranca()
'        Dim Criterio As String
'
'        Let Criterio = "ID_InstrucaoCobranca=" & Trim(Mid((ListViewInstrucaoCobranca.SelectedItem.Key), 4, Len(ListViewInstrucaoCobranca.SelectedItem.Key) - 3))
'
'        With rstInstrucaoCobranca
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
'Private Sub SListViewInstrucaoCobranca()
'        S_Message "Cria o cabecalho..."
'                    With ListViewInstrucaoCobranca
'                           .ColumnHeaders.Clear
'                           .ListItems.Clear
'                           .ColumnHeaders.Add , , "ID", 0
'                           .ColumnHeaders.Add , , "Código", 1000, lvwColumnLeft
'                           .ColumnHeaders.Add , , "Instruções de Cobrança", 4900, lvwColumnLeft
'                     End With
'
'        S_Message "Carga de registro..."
'                     With rstInstrucaoCobranca
'                            If .RecordCount > 0 Then
'                               .MoveLast
'                               .MoveFirst
'                               Do While Not .EOF
'                                           Set LiInstrucaoCobrancaID = ListViewInstrucaoCobranca.ListItems.Add(, "ID" & Str(!ID_InstrucaoCobranca), !ID_InstrucaoCobranca)
'                                           LiInstrucaoCobrancaID.SubItems(1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
'                                           LiInstrucaoCobrancaID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
'
'                                           rstInstrucaoCobranca.MoveNext
'                                Loop
'                            End If
'                   End With
'
'        S_EndOFMessage
'End Sub
'
'Private Sub SToFirstRegister()
'         If F_MoveRegister(rstInstrucaoCobranca, MOVE_FIRST, Me) Then SToLoad
'End Sub
'
'Private Sub SToPreviousRegister()
'         If F_MoveRegister(rstInstrucaoCobranca, MOVE_PREVIOUS, Me) Then SToLoad
'End Sub
'
'Private Sub SToNextRegister()
'         If F_MoveRegister(rstInstrucaoCobranca, MOVE_NEXT, Me) Then SToLoad
'End Sub
'
'Private Sub SToLastRegister()
'         If F_MoveRegister(rstInstrucaoCobranca, MOVE_LAST, Me) Then SToLoad
'End Sub
'
'Private Sub SToReport()
'          S_Reports "Lis_TabelaInstrucaoCobranca.rpt", "Tabela_InstrucaoCobranca", cOpcaoDireta, IIf(Trim(txtIDInstrucaoCobranca.Text) = vbNullString, 0, txtIDInstrucaoCobranca.Text)
'          S_EndOFMessage
'End Sub
'
'Private Sub SToSearch()
'        pToSearchGenerality(1) = "Busca_TabelaInstrucaoCobranca"
'        pToSearchGenerality(2) = Me.Name
'        pToSearchGenerality(3) = "InstrucaoCobranca"
'        pToSearchGenerality(4) = txtInstrucaoCobranca.Text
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
'        If Trim(txtIDInstrucaoCobranca.Text) = vbNullString Then
'           S_ErroBox "Sem InstrucaoCobranca ativa...", "Para poder excluir é necessário que a InstrucaoCobranca esta ativa em tela.", "Exclusão cancelada..."
'           GoTo GoSToExcluse
'        End If
'
'        If MsgBox("Deseja realmente Excluir esta Instrução de Cobrança ?", _
'                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                      "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
'
'        S_Message "Excluindo registro..."
'                        If F_ExcludeRegister("Tabela_InstrucaoCobranca", txtIDInstrucaoCobranca.Text, "InstrucaoCobranca") Then
'                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
'                           SOpenTable SqlViewInstrucaoCobranca, True
'                           SToNew
'                        Else
'                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
'                        End If
'                        SListViewInstrucaoCobranca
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
'                    If Not FInstrucaoCobranca("InstrucaoCobranca") Then Exit Sub
'
'        S_Message "Gravando..."
'                    With rstInstrucaoCobranca
'                           If Trim(txtIDInstrucaoCobranca.Text) = vbNullString Then
'                               .AddNew
'                           Else
'                                .Find "ID_InstrucaoCobranca=" & txtIDInstrucaoCobranca.Text, , adSearchBackward
'                                If Not rstInstrucaoCobranca.EOF Then
'                                   If MsgBox("InstrucaoCobranca já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
'                                Else
'                                    .AddNew
'                                End If
'                            End If
'
'                            !Descricao = IIf(Trim(txtInstrucaoCobranca.Text) = vbNullString, Null, txtInstrucaoCobranca.Text)
'                            !Codigo = IIf(Trim(txtCodigo.Text) = vbNullString, Null, txtCodigo.Text)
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
'        SListViewInstrucaoCobranca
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
'                        txtCodigo.SetFocus
'
'        Let lSave = False: S_Buttom "IO", lSave, Me
'        Let pRecordCountActual = rstInstrucaoCobranca.RecordCount
'        S_ShotCutKey IniToShowBarOfShortcut, rstInstrucaoCobranca.AbsolutePosition, rstInstrucaoCobranca.RecordCount, Me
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
'        With rstInstrucaoCobranca
'               If .BOF Then GoTo GoSToLoad
'               If .EOF Then GoTo GoSToLoad
'
'               S_Message "Carregando do informação do banco de dados..."
'                               txtIDInstrucaoCobranca.Text = !ID_InstrucaoCobranca
'                               If Not IsNull(!Descricao) Then txtInstrucaoCobranca.Text = !Descricao
'                               If Not IsNull(!Codigo) Then txtCodigo.Text = !Codigo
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
'Private Function FInstrucaoCobranca(Aba As String)
'        Dim Flag As Boolean
'        Let Flag = True
'
'        S_Message "Consistencia dos dados..."
'        Select Case Aba
'               Case "InstrucaoCobranca"
'                    If Trim(txtInstrucaoCobranca.Text) = vbNullString Then
'                       S_ErroBox "Campo em branco...", _
'                                   "O Campo InstrucaoCobranca não pode ficar vazio.  É um campo chave de busca e diferenciador de registro. Seu preechimento é obrigatório.", _
'                                   "Validação de Campo - InstrucaoCobranca"
'                       Flag = False
'                    End If
'               Case "Codigo"
'                    If Trim(txtCodigo.Text) = vbNullString Then
'                       S_ErroBox "Campo em branco...", _
'                                   "O Campo Código não pode ficar vazio. ", _
'                                   "Validação de Campo - Código"
'                       Flag = False
'                    End If
'        End Select
'
'        If Not Flag Then
'           Select Case Aba
'                  Case "InstrucaoCobranca": txtInstrucaoCobranca.SetFocus
'                  Case "Codigo": txtCodigo.SetFocus
'           End Select
'        End If
'
'        FInstrucaoCobranca = Flag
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
'                  Case vbKeyEscape: SToExit
'                  Case vbKeyControl
'                          Let CountControl = CountControl + 1
'                          Select Case CountControl
'                                    Case 0: txtInstrucaoCobranca.SetFocus
'                                    Case 1: ListViewInstrucaoCobranca.SetFocus
'                                    Case Else
'                                           Let CountControl = 0
'                                           txtInstrucaoCobranca.SetFocus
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
'        S_Message "Acionando Janela da Tabela de InstrucaoCobranca..."
'                    S_CenterFormsSon HBSLoc, TabelaInstrucaoCobranca, 800
'                    If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'                    Show
'
'        S_Message "Verificando se existe arquivo..."
'                    lResearchTables = F_ResearchTables("Tabela_InstrucaoCobranca")
'                    If Not lResearchTables Then
'                       S_ErroBox "Tabela não existe...", "A tabela InstrucaoCobranca não existe no banco de dados atual...", "Verificação de Tabelas..."
'                       S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, lResearchTables
'                       Exit Sub
'                    End If
'
'        S_Message "Estabelecendo Senteça de conexão..."
'                    Let SqlViewInstrucaoCobranca = "Select * " & _
'                                               "From Tabela_InstrucaoCobranca " & _
'                                               "Where ((Tabela_InstrucaoCobranca.FlagExclusao)=False) " & _
'                                               "Order By Tabela_InstrucaoCobranca.Descricao"
'                    SOpenTable SqlViewInstrucaoCobranca, False
'
'        S_Message "Configuraçao local..."
'                    Let lSave = False: S_Buttom "IO", lSave, Me
'                    Let CountControl = 1
'                    S_ShotCutKey IniToShowBarOfShortcut, rstInstrucaoCobranca.AbsolutePosition, rstInstrucaoCobranca.RecordCount, Me
'                    Let pRecordCountActual = rstInstrucaoCobranca.RecordCount
'                    SListViewInstrucaoCobranca
'
'        S_Message "Posicionamento de registro..."
'                    With rstInstrucaoCobranca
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
'            rstInstrucaoCobranca.Close
'            Set rstInstrucaoCobranca = Nothing
'        End If
'
'        If IniActionStartWindows Then
'           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
'        End If
'End Sub
'
'Private Sub ListViewInstrucaoCobranca_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
'        S_SortKeyListView ListViewInstrucaoCobranca, ColumnHeader.Index - 1
'End Sub
'
'Private Sub ListViewInstrucaoCobranca_DblClick()
'         SViewInstrucaoCobranca
'End Sub
'
'Private Sub ListViewInstrucaoCobranca_KeyPress(KeyAscii As Integer)
'         If KeyAscii = vbKeyReturn Then SViewInstrucaoCobranca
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
'        S_Message "Ativando auto busca pelo ID do InstrucaoCobranca..."
'                    If Trim(txtAutomatico.Text) <> vbNullString Then
'                        With rstInstrucaoCobranca
'                               If .RecordCount > 0 Then .MoveFirst
'                               .Find "ID_InstrucaoCobranca=" & txtAutomatico.Text
'                               If Not .EOF Then SToLoad
'                        End With
'                    End If
'
'        S_EndOFMessage
'End Sub
'
'Private Sub txtCodigo_Change()
'        Let lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtCodigo_GotFocus()
'        txtCodigo.SelLength = txtCodigo.MaxLength
'        txtCodigo.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            If FInstrucaoCobranca("Codigo") Then
'               With rstInstrucaoCobranca
'                    If .RecordCount > 0 Then .MoveFirst
'                    .Find "Codigo='" & txtCodigo.Text & "'"
'                    If Not .EOF Then SToLoad
'               End With
'               txtInstrucaoCobranca.SetFocus
'            End If
'        End If
'End Sub
'
'Private Sub txtCodigo_LostFocus()
'        txtCodigo.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtInstrucaoCobranca_Change()
'        TabelaInstrucaoCobranca.Caption = "(Tabela) Instruções de Cobrança: " & txtInstrucaoCobranca.Text
'        Let lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtInstrucaoCobranca_GotFocus()
'        txtInstrucaoCobranca.SelLength = txtInstrucaoCobranca.MaxLength
'        txtInstrucaoCobranca.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtInstrucaoCobranca_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            If FInstrucaoCobranca("InstrucaoCobranca") Then
'               If IniRegisterFieldLast Then SToSave
'            End If
'        End If
'End Sub
'
'Private Sub txtInstrucaoCobranca_LostFocus()
'        txtInstrucaoCobranca.BackColor = IniColorLostFocus
'End Sub
