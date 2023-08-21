VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form TabelaIndicadorOcorrencia 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Indicadores de Ocorrência"
   ClientHeight    =   5100
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9705
   Icon            =   "Tabela_IndicadorOcorrencia.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   5100
   ScaleWidth      =   9705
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
      Begin VB.TextBox txtIndicadorOcorrencia 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2880
         MaxLength       =   40
         TabIndex        =   1
         Top             =   480
         Width           =   5055
      End
      Begin VB.TextBox txtIDIndicadorOcorrencia 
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
      Begin MSComctlLib.ListView ListViewIndicadorOcorrencia 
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
         ToolTipText     =   "Descrição por extenso da IndicadorOcorrencia..."
         Top             =   240
         Width           =   3360
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "Tabela_IndicadorOcorrencia.frx":030A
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
         ToolTipText     =   "Descrição por extenso da IndicadorOcorrencia..."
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
            Picture         =   "Tabela_IndicadorOcorrencia.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_IndicadorOcorrencia.frx":0A68
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_IndicadorOcorrencia.frx":6D10
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_IndicadorOcorrencia.frx":7164
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_IndicadorOcorrencia.frx":92A0
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_IndicadorOcorrencia.frx":9B7C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_IndicadorOcorrencia.frx":9FD0
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_IndicadorOcorrencia.frx":A424
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_IndicadorOcorrencia.frx":A878
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_IndicadorOcorrencia.frx":ACCC
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   9705
      _ExtentX        =   17119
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
            Object.ToolTipText     =   "Navega para o primeiro Indicador de Ocorrência.  [Page Up]"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPreviuos"
            Object.ToolTipText     =   "Navega para o Indicador de Ocorrência anterior.  [Home]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próximo"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para o próximo Indicador de Ocorrência.  [End]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Último"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para o último Indicador de Ocorrência.  [Page Down]"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem dos Indicadores de Ocorrência.  [F4]"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nos Indicadores de Ocorrência.  [F5]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir um Indicador de Ocorrência.  [F6]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Indicador de Ocorrência.  [F7]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para um novo Indicador de Ocorrência.  [F8]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair da (Tabela) Indicadores de Ocorrência."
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
      Width           =   9705
      _ExtentX        =   17119
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_IndicadorOcorrencia.frx":108F0
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nos Indicadores de Ocorrência.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_IndicadorOcorrencia.frx":111CC
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir um Indicador de Ocorrência.  [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_IndicadorOcorrencia.frx":13308
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Indicador de Ocorrência.  [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_IndicadorOcorrencia.frx":13764
            Text            =   "F8_Incluir"
            TextSave        =   "F8_Incluir"
            Object.ToolTipText     =   "Limpar os campos para um novo Indicador de Ocorrência.  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Tabela_IndicadorOcorrencia.frx":19A0C
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair da (Tabela) Indicador de Ocorrência.  [ESC]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   3528
            MinWidth        =   3528
            Picture         =   "Tabela_IndicadorOcorrencia.frx":19E60
            Object.ToolTipText     =   "Indicador de Ocorrência atual. / Quantidade de Indicadores de Ocorrência."
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "TabelaIndicadorOcorrencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'Dim rstIndicadorOcorrencia As New adodb.Recordset
'Dim SqlViewIndicadorOcorrencia As String
'
'Dim lSave As Boolean
'Dim lResearchTables As Boolean
'Dim pRecordCountActual
'Dim LiIndicadorOcorrenciaID As ListItem
'Dim CountControl As Integer
'
'Private Sub SOpenTable(argView As String, argFlag As Boolean)
'          If argFlag Then rstIndicadorOcorrencia.Close
'          Set rstIndicadorOcorrencia = CreateObject("ADODB.RecordSet")
'          Set rstIndicadorOcorrencia.ActiveConnection = CnnConexao
'          rstIndicadorOcorrencia.Open argView, , adOpenKeyset, adCmdTable
'End Sub
'
'Private Sub SViewIndicadorOcorrencia()
'        Dim Criterio As String
'
'        Let Criterio = "ID_IndicadorOcorrencia=" & Trim(Mid((ListViewIndicadorOcorrencia.SelectedItem.Key), 4, Len(ListViewIndicadorOcorrencia.SelectedItem.Key) - 3))
'
'        With rstIndicadorOcorrencia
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
'Private Sub SListViewIndicadorOcorrencia()
'        S_Message "Cria o cabecalho..."
'                    With ListViewIndicadorOcorrencia
'                           .ColumnHeaders.Clear
'                           .ListItems.Clear
'                           .ColumnHeaders.Add , , "ID", 0
'                           .ColumnHeaders.Add , , "Código", 1000, lvwColumnLeft
'                           .ColumnHeaders.Add , , "Indicador de Ocorrência", 4900, lvwColumnLeft
'                     End With
'
'        S_Message "Carga de registro..."
'                     With rstIndicadorOcorrencia
'                            If .RecordCount > 0 Then
'                               .MoveLast
'                               .MoveFirst
'                               Do While Not .EOF
'                                           Set LiIndicadorOcorrenciaID = ListViewIndicadorOcorrencia.ListItems.Add(, "ID" & Str(!ID_IndicadorOcorrencia), !ID_IndicadorOcorrencia)
'                                           LiIndicadorOcorrenciaID.SubItems(1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
'                                           LiIndicadorOcorrenciaID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
'
'                                           rstIndicadorOcorrencia.MoveNext
'                                Loop
'                            End If
'                   End With
'
'        S_EndOFMessage
'End Sub
'
'Private Sub SToFirstRegister()
'         if F_MoveRegister( rstIndicadorOcorrencia, MOVE_FIRST, Me
'        SToLoad
'End Sub
'
'Private Sub SToPreviousRegister()
'         if F_MoveRegister( rstIndicadorOcorrencia, MOVE_PREVIOUS, Me
'        SToLoad
'End Sub
'
'Private Sub SToNextRegister()
'         if F_MoveRegister( rstIndicadorOcorrencia, MOVE_NEXT, Me
'        SToLoad
'End Sub
'
'Private Sub SToLastRegister()
'         if F_MoveRegister( rstIndicadorOcorrencia, MOVE_LAST, Me
'        SToLoad
'End Sub
'
'Private Sub SToReport()
'          S_Reports "Lis_TabelaIndicadorOcorrencia.rpt", "Tabela_IndicadorOcorrencia", cOpcaoDireta, IIf(Trim(txtIDIndicadorOcorrencia.Text) = vbNullString, 0, txtIDIndicadorOcorrencia.Text)
'          S_EndOFMessage
'End Sub
'
'Private Sub SToSearch()
'        pToSearchGenerality(1) = "Busca_TabelaIndicadorOcorrencia"
'        pToSearchGenerality(2) = Me.Name
'        pToSearchGenerality(3) = "IndicadorOcorrencia"
'        pToSearchGenerality(4) = txtIndicadorOcorrencia.Text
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
'        If Trim(txtIDIndicadorOcorrencia.Text) = vbNullString Then
'           S_ErroBox "Sem IndicadorOcorrencia ativa...", "Para poder excluir é necessário que a IndicadorOcorrencia esta ativa em tela.", "Exclusão cancelada..."
'           GoTo GoSToExcluse
'        End If
'
'        If MsgBox("Deseja realmente Excluir este Indicador de Ocorrência ?", _
'                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                      "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
'
'        S_Message "Excluindo registro..."
'                        If F_ExcludeRegister("Tabela_IndicadorOcorrencia", txtIDIndicadorOcorrencia.Text, "IndicadorOcorrencia") Then
'                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
'                           SOpenTable SqlViewIndicadorOcorrencia, True
'                           SToNew
'                        Else
'                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
'                        End If
'                        SListViewIndicadorOcorrencia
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
'                    If Not FIndicadorOcorrencia("IndicadorOcorrencia") Then Exit Sub
'
'        S_Message "Gravando..."
'                    With rstIndicadorOcorrencia
'                           If Trim(txtIDIndicadorOcorrencia.Text) = vbNullString Then
'                               .AddNew
'                           Else
'                                .Find "ID_IndicadorOcorrencia=" & txtIDIndicadorOcorrencia.Text, , adSearchBackward
'                                If Not rstIndicadorOcorrencia.EOF Then
'                                   If MsgBox("IndicadorOcorrencia já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
'                                Else
'                                    .AddNew
'                                End If
'                            End If
'
'                            !Descricao = IIf(Trim(txtIndicadorOcorrencia.Text) = vbNullString, Null, txtIndicadorOcorrencia.Text)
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
'        SListViewIndicadorOcorrencia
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
'        Let pRecordCountActual = rstIndicadorOcorrencia.RecordCount
'        S_ShotCutKey IniToShowBarOfShortcut, rstIndicadorOcorrencia.AbsolutePosition, rstIndicadorOcorrencia.RecordCount, Me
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
'        With rstIndicadorOcorrencia
'               If .BOF Then GoTo GoSToLoad
'               If .EOF Then GoTo GoSToLoad
'
'               S_Message "Carregando do informação do banco de dados..."
'                               txtIDIndicadorOcorrencia.Text = !ID_IndicadorOcorrencia
'                               If Not IsNull(!Descricao) Then txtIndicadorOcorrencia.Text = !Descricao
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
'Private Function FIndicadorOcorrencia(Aba As String)
'        Dim Flag As Boolean
'        Let Flag = True
'
'        S_Message "Consistencia dos dados..."
'        Select Case Aba
'               Case "IndicadorOcorrencia"
'                    If Trim(txtIndicadorOcorrencia.Text) = vbNullString Then
'                       S_ErroBox "Campo em branco...", _
'                                   "O Campo IndicadorOcorrencia não pode ficar vazio.  É um campo chave de busca e diferenciador de registro. Seu preechimento é obrigatório.", _
'                                   "Validação de Campo - IndicadorOcorrencia"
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
'                  Case "IndicadorOcorrencia": txtIndicadorOcorrencia.SetFocus
'                  Case "Codigo": txtCodigo.SetFocus
'           End Select
'        End If
'
'        FIndicadorOcorrencia = Flag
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
'                  Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
'                  Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
'                  Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew
'                  Case vbKeyEscape: SToExit
'                  Case vbKeyControl
'                          Let CountControl = CountControl + 1
'                          Select Case CountControl
'                                    Case 0: txtIndicadorOcorrencia.SetFocus
'                                    Case 1: ListViewIndicadorOcorrencia.SetFocus
'                                    Case Else
'                                           Let CountControl = 0
'                                           txtIndicadorOcorrencia.SetFocus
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
'        S_Message "Acionando Janela da Tabela de IndicadorOcorrencia..."
'                    S_CenterFormsSon HBSLoc, TabelaIndicadorOcorrencia, 800
'                    If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'                    Show
'
'        S_Message "Verificando se existe arquivo..."
'                    lResearchTables = F_ResearchTables("Tabela_IndicadorOcorrencia")
'                    If Not lResearchTables Then
'                       S_ErroBox "Tabela não existe...", "A tabela IndicadorOcorrencia não existe no banco de dados atual...", "Verificação de Tabelas..."
'                       S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, lResearchTables
'                       Exit Sub
'                    End If
'
'        S_Message "Estabelecendo Senteça de conexão..."
'                    Let SqlViewIndicadorOcorrencia = "Select * " & _
'                                               "From Tabela_IndicadorOcorrencia " & _
'                                               "Where ((Tabela_IndicadorOcorrencia.FlagExclusao)=False) " & _
'                                               "Order By Tabela_IndicadorOcorrencia.Descricao"
'                    SOpenTable SqlViewIndicadorOcorrencia, False
'
'        S_Message "Configuraçao local..."
'                    Let lSave = False: S_Buttom "IO", lSave, Me
'                    Let CountControl = 1
'                    S_ShotCutKey IniToShowBarOfShortcut, rstIndicadorOcorrencia.AbsolutePosition, rstIndicadorOcorrencia.RecordCount, Me
'                    Let pRecordCountActual = rstIndicadorOcorrencia.RecordCount
'                    SListViewIndicadorOcorrencia
'
'        S_Message "Posicionamento de registro..."
'                    With rstIndicadorOcorrencia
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
'            rstIndicadorOcorrencia.Close
'            Set rstIndicadorOcorrencia = Nothing
'        End If
'
'        If IniActionStartWindows Then
'           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
'        End If
'End Sub
'
'Private Sub ListViewIndicadorOcorrencia_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
'        S_SortKeyListView ListViewIndicadorOcorrencia, ColumnHeader.Index - 1
'End Sub
'
'Private Sub ListViewIndicadorOcorrencia_DblClick()
'         SViewIndicadorOcorrencia
'End Sub
'
'Private Sub ListViewIndicadorOcorrencia_KeyPress(KeyAscii As Integer)
'         If KeyAscii = vbKeyReturn Then SViewIndicadorOcorrencia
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
'        S_Message "Ativando auto busca pelo ID do IndicadorOcorrencia..."
'                    If Trim(txtAutomatico.Text) <> vbNullString Then
'                        With rstIndicadorOcorrencia
'                               If .RecordCount > 0 Then .MoveFirst
'                               .Find "ID_IndicadorOcorrencia=" & txtAutomatico.Text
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
'            If FIndicadorOcorrencia("Codigo") Then
'               With rstIndicadorOcorrencia
'                    If .RecordCount > 0 Then .MoveFirst
'                    .Find "Codigo='" & txtCodigo.Text & "'"
'                    If Not .EOF Then SToLoad
'               End With
'               txtIndicadorOcorrencia.SetFocus
'            End If
'        End If
'End Sub
'
'Private Sub txtCodigo_LostFocus()
'        txtCodigo.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtIndicadorOcorrencia_Change()
'        TabelaIndicadorOcorrencia.Caption = "(Tabela) Indicador de Ocorrência: " & txtIndicadorOcorrencia.Text
'        Let lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtIndicadorOcorrencia_GotFocus()
'        txtIndicadorOcorrencia.SelLength = txtIndicadorOcorrencia.MaxLength
'        txtIndicadorOcorrencia.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtIndicadorOcorrencia_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            If FIndicadorOcorrencia("IndicadorOcorrencia") Then
'               If IniRegisterFieldLast Then SToSave
'            End If
'        End If
'End Sub
'
'Private Sub txtIndicadorOcorrencia_LostFocus()
'        txtIndicadorOcorrencia.BackColor = IniColorLostFocus
'End Sub
