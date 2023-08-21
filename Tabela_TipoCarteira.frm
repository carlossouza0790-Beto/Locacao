VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form TabelaTipoCarteira 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Tipos de Carteira"
   ClientHeight    =   5100
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9735
   Icon            =   "Tabela_TipoCarteira.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   5100
   ScaleWidth      =   9735
   Begin VB.Frame Frame1 
      Height          =   3855
      Left            =   0
      TabIndex        =   2
      Top             =   840
      Width           =   9735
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
      Begin VB.TextBox txtTipoCarteira 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2880
         MaxLength       =   40
         TabIndex        =   1
         Top             =   480
         Width           =   5055
      End
      Begin VB.TextBox txtIDTipoCarteira 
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
      Begin MSComctlLib.ListView ListViewTipoCarteira 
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
         ToolTipText     =   "Descrição por extenso da TipoCarteira..."
         Top             =   240
         Width           =   3360
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "Tabela_TipoCarteira.frx":08CA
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
         ToolTipText     =   "Descrição por extenso da TipoCarteira..."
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
            Picture         =   "Tabela_TipoCarteira.frx":1194
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoCarteira.frx":15E8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoCarteira.frx":7890
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoCarteira.frx":7CE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoCarteira.frx":9E20
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoCarteira.frx":A6FC
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoCarteira.frx":AB50
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoCarteira.frx":AFA4
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoCarteira.frx":B3F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoCarteira.frx":B84C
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
            Caption         =   "Primeiro"
            Key             =   "keyFirst"
            Object.ToolTipText     =   "Navega para o primeiro Tipo de Carteira.  [Page Up]"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPreviuos"
            Object.ToolTipText     =   "Navega para o Tipo de Carteira anterior.  [Home]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próximo"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para o próximo Tipo de Carteira.  [End]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Último"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para o último Tipo de Carteira.  [Page Down]"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem dos Tipos de Carteira.  [F4]"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nos Tipos de Carteira.  [F5]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir um Tipo de Carteira.  [F6]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Tipo de Carteira.  [F7]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para um novo Tipo de Carteira.  [F8]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair da (Tabela) Tipo de Carteira.  [ESC]"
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
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_TipoCarteira.frx":11470
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nos Tipos de Carteira.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_TipoCarteira.frx":11D4C
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir um Tipo de Carteira.  [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_TipoCarteira.frx":13E88
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar um Tipo de Carteira.  [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_TipoCarteira.frx":142E4
            Text            =   "F8_Incluir"
            TextSave        =   "F8_Incluir"
            Object.ToolTipText     =   "Limpar os campos para um novo Tipo de Carteira.  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Tabela_TipoCarteira.frx":1A58C
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair da (Tabela) Tipos de Carteira.  [ESC]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   3528
            MinWidth        =   3528
            Object.ToolTipText     =   "Tipo de Carteira atual. / Quantidade de Tipos de Carteira."
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "TabelaTipoCarteira"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'Dim rstTipoCarteira As New adodb.Recordset
'Dim SqlViewTipoCarteira As String
'
'Dim lSave As Boolean
'Dim lResearchTables As Boolean
'Dim pRecordCountActual
'Dim LiTipoCarteiraID As ListItem
'Dim CountControl As Integer
'
'Private Sub SOpenTable(argView As String, argFlag As Boolean)
'          If argFlag Then rstTipoCarteira.Close
'          Set rstTipoCarteira = CreateObject("ADODB.RecordSet")
'          Set rstTipoCarteira.ActiveConnection = CnnConexao
'          rstTipoCarteira.Open argView, , adOpenKeyset, adCmdTable
'End Sub
'
'Private Sub SViewTipoCarteira()
'        Dim Criterio As String
'
'        Let Criterio = "ID_TipoCarteira=" & Trim(Mid((ListViewTipoCarteira.SelectedItem.Key), 4, Len(ListViewTipoCarteira.SelectedItem.Key) - 3))
'
'        With rstTipoCarteira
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
'Private Sub SListViewTipoCarteira()
'        S_Message "Cria o cabecalho..."
'                    With ListViewTipoCarteira
'                           .ColumnHeaders.Clear
'                           .ListItems.Clear
'                           .ColumnHeaders.Add , , "ID", 0
'                           .ColumnHeaders.Add , , "Código", 1000, lvwColumnLeft
'                           .ColumnHeaders.Add , , "Tipo de Carteira", 4900, lvwColumnLeft
'                     End With
'
'        S_Message "Carga de registro..."
'                     With rstTipoCarteira
'                            If .RecordCount > 0 Then
'                               .MoveLast
'                               .MoveFirst
'                               Do While Not .EOF
'                                           Set LiTipoCarteiraID = ListViewTipoCarteira.ListItems.Add(, "ID" & Str(!ID_TipoCarteira), !ID_TipoCarteira)
'                                           LiTipoCarteiraID.SubItems(1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
'                                           LiTipoCarteiraID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
'
'                                           rstTipoCarteira.MoveNext
'                                Loop
'                            End If
'                   End With
'
'        S_EndOFMessage
'End Sub
'
'Private Sub SToFirstRegister()
'        If F_MoveRegister(rstTipoCarteira, MOVE_FIRST, Me) Then SToLoad
'End Sub
'
'Private Sub SToPreviousRegister()
'        If F_MoveRegister(rstTipoCarteira, MOVE_PREVIOUS, Me) Then SToLoad
'End Sub
'
'Private Sub SToNextRegister()
'        If F_MoveRegister(rstTipoCarteira, MOVE_NEXT, Me) Then SToLoad
'End Sub
'
'Private Sub SToLastRegister()
'        If F_MoveRegister(rstTipoCarteira, MOVE_LAST, Me) Then SToLoad
'End Sub
'
'Private Sub SToReportPrinter()
'          S_Reports "Lis_TabelaTipoCarteira.rpt", "Tabela_TipoCarteira", cOpcaoDireta, IIf(Trim(txtIDTipoCarteira.Text) = vbNullString, 0, txtIDTipoCarteira.Text)
'          S_EndOFMessage
'End Sub
'
'Private Sub SToSearch()
'        pToSearchGenerality(1) = "Busca_TabelaTipoCarteira"
'        pToSearchGenerality(2) = Me.Name
'        pToSearchGenerality(3) = "TipoCarteira"
'        pToSearchGenerality(4) = txtTipoCarteira.Text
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
'        If Trim(txtIDTipoCarteira.Text) = vbNullString Then
'           S_ErroBox "Sem TipoCarteira ativa...", "Para poder excluir é necessário que a TipoCarteira esta ativa em tela.", "Exclusão cancelada..."
'           GoTo GoSToExcluse
'        End If
'
'        If MsgBox("Deseja realmente Excluir este Tipo de Carteira ?", _
'                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                      "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
'
'        S_Message "Excluindo registro..."
'                        If F_ExcludeRegister("Tabela_TipoCarteira", txtIDTipoCarteira.Text, "TipoCarteira") Then
'                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
'                           SOpenTable SqlViewTipoCarteira, True
'                           SToNew
'                        Else
'                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
'                        End If
'                        SListViewTipoCarteira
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
'                    If Not FTipoCarteira("TipoCarteira") Then Exit Sub
'
'        S_Message "Gravando..."
'                    With rstTipoCarteira
'                           If Trim(txtIDTipoCarteira.Text) = vbNullString Then
'                               .AddNew
'                           Else
'                                .Find "ID_TipoCarteira=" & txtIDTipoCarteira.Text, , adSearchBackward
'                                If Not rstTipoCarteira.EOF Then
'                                   If MsgBox("TipoCarteira já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
'                                Else
'                                    .AddNew
'                                End If
'                            End If
'
'                            !Descricao = IIf(Trim(txtTipoCarteira.Text) = vbNullString, Null, txtTipoCarteira.Text)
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
'        SListViewTipoCarteira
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
'        Let pRecordCountActual = rstTipoCarteira.RecordCount
'        S_ShotCutKey IniToShowBarOfShortcut, rstTipoCarteira.AbsolutePosition, rstTipoCarteira.RecordCount, Me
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
'        With rstTipoCarteira
'               If .BOF Then GoTo GoSToLoad
'               If .EOF Then GoTo GoSToLoad
'
'               S_Message "Carregando do informação do banco de dados..."
'                               txtIDTipoCarteira.Text = !ID_TipoCarteira
'                               If Not IsNull(!Descricao) Then txtTipoCarteira.Text = !Descricao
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
'Private Function FTipoCarteira(Aba As String)
'        Dim Flag As Boolean
'        Let Flag = True
'
'        S_Message "Consistencia dos dados..."
'        Select Case Aba
'               Case "TipoCarteira"
'                    If Trim(txtTipoCarteira.Text) = vbNullString Then
'                       S_ErroBox "Campo em branco...", _
'                                   "O Campo TipoCarteira não pode ficar vazio.  É um campo chave de busca e diferenciador de registro. Seu preechimento é obrigatório.", _
'                                   "Validação de Campo - TipoCarteira"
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
'                  Case "TipoCarteira": txtTipoCarteira.SetFocus
'                  Case "Codigo": txtCodigo.SetFocus
'           End Select
'        End If
'
'        FTipoCarteira = Flag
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
'                  Case vbKeyF4: SToReportPrinter
'                  Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch
'                  Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
'                  Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
'                  Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew
'                  Case vbKeyEscape: SToExit
'                  Case vbKeyControl
'                          Let CountControl = CountControl + 1
'                          Select Case CountControl
'                                    Case 0: txtTipoCarteira.SetFocus
'                                    Case 1: ListViewTipoCarteira.SetFocus
'                                    Case Else
'                                           Let CountControl = 0
'                                           txtTipoCarteira.SetFocus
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
'        S_Message "Acionando Janela da Tabela de TipoCarteira..."
'                    S_CenterFormsSon HBSLoc, TabelaTipoCarteira, 800
'                    If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'                    Show
'
'        S_Message "Verificando se existe arquivo..."
'                    lResearchTables = F_ResearchTables("Tabela_TipoCarteira")
'                    If Not lResearchTables Then
'                       S_ErroBox "Tabela não existe...", "A tabela TipoCarteira não existe no banco de dados atual...", "Verificação de Tabelas..."
'                       S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, lResearchTables
'                       Exit Sub
'                    End If
'
'        S_Message "Estabelecendo Senteça de conexão..."
'                    Let SqlViewTipoCarteira = "Select * " & _
'                                               "From Tabela_TipoCarteira " & _
'                                               "Where ((Tabela_TipoCarteira.FlagExclusao)=False) " & _
'                                               "Order By Tabela_TipoCarteira.Descricao"
'                    SOpenTable SqlViewTipoCarteira, False
'
'        S_Message "Configuraçao local..."
'                    Let lSave = False: S_Buttom "IO", lSave, Me
'                    Let CountControl = 1
'                    S_ShotCutKey IniToShowBarOfShortcut, rstTipoCarteira.AbsolutePosition, rstTipoCarteira.RecordCount, Me
'                    Let pRecordCountActual = rstTipoCarteira.RecordCount
'                    SListViewTipoCarteira
'
'        S_Message "Posicionamento de registro..."
'                    With rstTipoCarteira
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
'            rstTipoCarteira.Close
'            Set rstTipoCarteira = Nothing
'        End If
'
'        If IniActionStartWindows Then
'           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
'        End If
'End Sub
'
'Private Sub ListViewTipoCarteira_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
'        S_SortKeyListView ListViewTipoCarteira, ColumnHeader.Index - 1
'End Sub
'
'Private Sub ListViewTipoCarteira_DblClick()
'         SViewTipoCarteira
'End Sub
'
'Private Sub ListViewTipoCarteira_KeyPress(KeyAscii As Integer)
'         If KeyAscii = vbKeyReturn Then SViewTipoCarteira
'End Sub
'
'Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
'        Select Case Button.Key
'               Case "keyExit": SToExit
'               Case "keyNew": SToNew
'               Case "keySave": SToSave
'               Case "keyExclude": SToExclude
'               Case "keySearch": SToSearch
'               Case "keyReport": SToReportPrinter
'               Case "keyLast": SToLastRegister
'               Case "keyNext": SToNextRegister
'               Case "keyPrevious": SToPreviousRegister
'               Case "keyFirst": SToFirstRegister
'        End Select
'End Sub
'
'Private Sub txtAutomatico_Change()
'        S_Message "Ativando auto busca pelo ID do TipoCarteira..."
'                    If Trim(txtAutomatico.Text) <> vbNullString Then
'                        With rstTipoCarteira
'                               If .RecordCount > 0 Then .MoveFirst
'                               .Find "ID_TipoCarteira=" & txtAutomatico.Text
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
'            If FTipoCarteira("Codigo") Then
'               With rstTipoCarteira
'                    If .RecordCount > 0 Then .MoveFirst
'                    .Find "Codigo='" & txtCodigo.Text & "'"
'                    If Not .EOF Then SToLoad
'               End With
'               txtTipoCarteira.SetFocus
'            End If
'        End If
'End Sub
'
'Private Sub txtCodigo_LostFocus()
'        txtCodigo.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtTipoCarteira_Change()
'        TabelaTipoCarteira.Caption = "(Tabela) Tipo de Carteira: " & txtTipoCarteira.Text
'        Let lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtTipoCarteira_GotFocus()
'        txtTipoCarteira.SelLength = txtTipoCarteira.MaxLength
'        txtTipoCarteira.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtTipoCarteira_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            If FTipoCarteira("TipoCarteira") Then
'               If IniRegisterFieldLast Then SToSave
'            End If
'        End If
'End Sub
'
'Private Sub txtTipoCarteira_LostFocus()
'        txtTipoCarteira.BackColor = IniColorLostFocus
'End Sub
