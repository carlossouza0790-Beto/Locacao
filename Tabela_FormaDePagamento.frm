VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form TabelaFormaDePagamento 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Forma de Pagamento"
   ClientHeight    =   5910
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10545
   Icon            =   "Tabela_FormaDePagamento.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   5910
   ScaleWidth      =   10545
   Begin VB.Frame FrameFormaDePagamento 
      Height          =   4695
      Index           =   0
      Left            =   60
      TabIndex        =   3
      Top             =   840
      Width           =   10455
      Begin VB.TextBox txtFormaDePagamento 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2160
         MaxLength       =   10
         TabIndex        =   0
         ToolTipText     =   "Informe a Classificação Fiscal."
         Top             =   600
         Width           =   7575
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   0
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   9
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
         TabIndex        =   7
         Top             =   1320
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00F0F0F0&
         Height          =   300
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   2
         ToolTipText     =   "Informe o código da Classificação Fiscal."
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox txtIDFormaDePagamento 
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
      Begin MSComctlLib.ListView ListViewFormaDePagamento 
         Height          =   3615
         Left            =   2160
         TabIndex        =   1
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   960
         Width           =   7575
         _ExtentX        =   13361
         _ExtentY        =   6376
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
         Left            =   945
         TabIndex        =   10
         ToolTipText     =   "Informe a forma de pagamento (seprados por barra)."
         Top             =   630
         Width           =   1140
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   9840
         Picture         =   "Tabela_FormaDePagamento.frx":030A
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
         Left            =   1380
         TabIndex        =   5
         ToolTipText     =   "Descrição por extenso da FormaDePagamento..."
         Top             =   270
         Width           =   705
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
            Picture         =   "Tabela_FormaDePagamento.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FormaDePagamento.frx":0A68
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FormaDePagamento.frx":6D10
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FormaDePagamento.frx":7164
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FormaDePagamento.frx":92A0
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FormaDePagamento.frx":9B7C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FormaDePagamento.frx":9FD0
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FormaDePagamento.frx":A424
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FormaDePagamento.frx":A878
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_FormaDePagamento.frx":ACCC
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
      Width           =   10545
      _ExtentX        =   18600
      _ExtentY        =   1429
      ButtonWidth     =   1402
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
            Object.ToolTipText     =   "Navega para a primeira Condição de Pagamento.  [Page Up]"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPrevious"
            Object.ToolTipText     =   "Navega para a Condição de Pagamento anterior.  [Home]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próxima"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para a próxima Condição de Pagamento.  [End]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Última"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para a última Condição de Pagamento.  [Page Down]"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem das Condições de Pagamento. [F4]."
            ImageIndex      =   10
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nas Condições de Pagamento.  [F5]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir uma Condição de Pagamento.   [F6]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar uma Condição de Pagamento.  [F7]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para uma nova Condição de Pagamento.  [F8]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair da (Tabela) Condição de Pagamento.  [ESC]"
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
      Top             =   5535
      Width           =   10545
      _ExtentX        =   18600
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_FormaDePagamento.frx":108F0
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nas Condições de Pagamento.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_FormaDePagamento.frx":111CC
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir uma Condição de Pagamento.  [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_FormaDePagamento.frx":13308
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar uma Condição de Pagamento.  [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_FormaDePagamento.frx":1375C
            Text            =   "F8_Incluir"
            TextSave        =   "F8_Incluir"
            Object.ToolTipText     =   "Limpar os campos para uma nova Condição de Pagamento.  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Tabela_FormaDePagamento.frx":19A04
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair da (Tabela) Condições de Pagamento.  [ESC]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   4410
            MinWidth        =   4410
            Picture         =   "Tabela_FormaDePagamento.frx":19E58
            Object.ToolTipText     =   "Condição de Pagamento atual. / Quantidade de Condições de Pagamento."
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "TabelaFormaDePagamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstFormaDePagamento As New ADODB.Recordset
Dim SqlViewFormaDePagamento As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiFormaDePagamentoID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstFormaDePagamento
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
          S_Reports "rptFaturamentoFormaDePagamento.rpt", "Faturamento_TabelaFormaDePagamento", cOpcaoDireta, IIf(Trim(txtIDFormaDePagamento.Text) = vbNullString, 0, txtIDFormaDePagamento.Text)
          S_EndOFMessage
End Sub

Private Sub SViewFormaDePagamento()
        Dim Criterio As String
        
        Let Criterio = "ID_FormaDePagamento=" & Trim(Mid((ListViewFormaDePagamento.SelectedItem.Key), 4, Len(ListViewFormaDePagamento.SelectedItem.Key) - 3))
        
        With rstFormaDePagamento
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SListViewFormaDePagamento()
        S_Message "Carregando Consulta..."
                  Dim rstListViewFormaDePagamento As New ADODB.Recordset
                  Dim SqlViewListViewFormaDePagamento As String
                  
                  Let SqlViewListViewFormaDePagamento = "SPFaturamento_ListViewTabelaFormaDePagamento"
                  Set rstListViewFormaDePagamento = CreateObject("ADODB.RecordSet")
                  Set rstListViewFormaDePagamento.ActiveConnection = CnnConexao
                  rstListViewFormaDePagamento.Open SqlViewListViewFormaDePagamento, , adOpenForwardOnly, adLockReadOnly
                  
        S_Message "Cria o cabecalho..."
                    With ListViewFormaDePagamento
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Código", 800, lvwColumnRight
                           .ColumnHeaders.Add , , "Descrição", 6000, lvwColumnLeft
                     End With
                     
        S_Message "Carga de registro..."
                  With rstListViewFormaDePagamento
                       S_ShotCutKey IniToShowBarOfShortcut, .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiFormaDePagamentoID = ListViewFormaDePagamento.ListItems.Add(, "ID" & Str(!ID_FormaDePagamento), !ID_FormaDePagamento)
                                   LiFormaDePagamentoID.SubItems(1) = F_Zero(CStr(IIf(IsNull(!ID_FormaDePagamento), vbNullString, !ID_FormaDePagamento)), 4)
                                   LiFormaDePagamentoID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                   
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewFormaDePagamento.Close
        Set rstListViewFormaDePagamento = Nothing
        S_ListViewColor Me, ListViewFormaDePagamento, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
         If F_MoveRegister(rstFormaDePagamento, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
         If F_MoveRegister(rstFormaDePagamento, MOVE_PREVIOUS, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToNextRegister()
         If F_MoveRegister(rstFormaDePagamento, MOVE_NEXT, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToLastRegister()
         If F_MoveRegister(rstFormaDePagamento, MOVE_LAST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Faturamento_TabelaFormaDePagamento|ID_FormaDePagamento/Descricao|ID_FormaDePagamento/Descricao|0|2"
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

        If Trim(txtIDFormaDePagamento.Text) = vbNullString Then
           S_ErroBox "Sem Forma de Pagamento ativa...", "Para poder excluir é necessário que a Forma de Pagamento esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If
                    
        If MsgBox("Deseja realmente Excluir esta Forma de Pagamento ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
                    
        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Faturamento_TabelaFormaDePagamento", txtIDFormaDePagamento.Text, "FormaDePagamento") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewFormaDePagamento
                    
GoSToExcluse:
        S_EndOFMessage
        Exit Sub

errGoSToExclude:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToExclude", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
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
                    If Not FFormaDePagamento("FormaDePagamento") Then Exit Sub
                    
        S_Message "Gravando..."
                    With rstFormaDePagamento
                           If Trim(txtIDFormaDePagamento.Text) = vbNullString Then
                               .AddNew
                           Else
                                .Find "ID_FormaDePagamento=" & txtIDFormaDePagamento.Text, , adSearchBackward
                                If Not rstFormaDePagamento.EOF Then
                                   If MsgBox("Forma de Pagamento já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                Else
                                    .AddNew
                                End If
                            End If
                    
                            !Descricao = IIf(Trim(txtFormaDePagamento.Text) = vbNullString, Null, txtFormaDePagamento.Text)
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update
                            
                            SPosicionamento
                   End With
                   
        SListViewFormaDePagamento
        
        Let lSave = False: S_Buttom "IO", lSave, Me
        
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToSave", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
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
                             If TypeOf Controles Is Combo Then Controles.ID = 0
                        Next
                        txtFormaDePagamento.SetFocus
        
        Let lSave = False: S_Buttom "IO", lSave, Me
        Let pRecordCountActual = rstFormaDePagamento.RecordCount
        S_ShotCutKey IniToShowBarOfShortcut, rstFormaDePagamento.AbsolutePosition, rstFormaDePagamento.RecordCount, Me
        
        S_EndOFMessage
        Exit Sub
        
errGoSToNew:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToNew", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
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
        
        With rstFormaDePagamento
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
                          txtIDFormaDePagamento.Text = !ID_FormaDePagamento
                          txtCodigo.Text = F_Zero(CStr(!ID_FormaDePagamento), 4)
                          txtFormaDePagamento.Text = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                          If IsNull(!DataCadastro) Then !DataCadastro = Date
                               
                          S_ShotCutKey IniToShowBarOfShortcut, .AbsolutePosition, .RecordCount, Me
        End With
        
GoSToLoad:
        S_EndOFMessage
        Exit Sub
        
errGoSToLoad:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Function FFormaDePagamento(Aba As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "FormaDePagamento"
                    If Trim(txtFormaDePagamento.Text) = vbNullString Then
                       S_ErroBox "A Forma de Pagamento não foi preenchida...", _
                                 "Informe o código da Forma de Pagamento que deseja.", _
                                 "Validação de Campo - Forma de Pagamento."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case Aba
                  Case "FormaDePagamento": txtFormaDePagamento.SetFocus
           End Select
        End If
        
        FFormaDePagamento = Flag
        S_EndOFMessage
End Function

Private Sub ComboTipoDeIPI_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then SToSave
        End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
                  Case vbKeyF4: SToReport
                  Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch
                  Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
                  Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
                  Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew
                  Case vbKeyHome: If Shift = 1 Then SToNextRegister
                  Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
                  Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
                  Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
                  Case vbKeyEscape: SToExit
                  Case vbKeyControl
                          Let CountControl = CountControl + 1
                          Select Case CountControl
                                    Case 0: txtFormaDePagamento.SetFocus
                                    Case 1: ListViewFormaDePagamento.SetFocus
                                    Case Else
                                           Let CountControl = 0
                                           txtFormaDePagamento.SetFocus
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
        
        S_Message "Janela da Tabela de Forma de Pagamento..."
                  Let VersaoWin = "V1.0.0.1 - Tabela de Forma de Pagamento"
                  S_CenterFormsSon GestaoEmpresarial, Me, 800
                  If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                  Me.Caption = VersaoWin
                  Show
        
        S_Message "Configurar os botões"
                  With ToolBarMenu
                       .Buttons(1).Caption = "Primeira": .Buttons(1).ToolTipText = "Navegar para a Primeira Forma de Pagamento. [Shift + PageUp]"
                       .Buttons(2).Caption = "Anterior": .Buttons(2).ToolTipText = "Navegar para a Forma de Pagamento Anterior. [Shift + Home]"
                       .Buttons(3).Caption = "Próxima": .Buttons(3).ToolTipText = "Navegar para a Próxima Forma de Pagamento. [Shift + End]"
                       .Buttons(4).Caption = "Última": .Buttons(4).ToolTipText = "Navegar para a Última Forma de Pagamento. [Shift + PageDown]"
                       
                       .Buttons(6).Caption = "Relatório": .Buttons(6).ToolTipText = "Listagem de todas as Formas de Pagamento. [F4]"
                       .Buttons(8).Caption = "Pesquisa": .Buttons(8).ToolTipText = "Pesquisa Forma de Pagamento. [F5]"
                       .Buttons(10).Caption = "Excluir": .Buttons(10).ToolTipText = "Excluir o FormaDePagamento. [F6]"
                       .Buttons(11).Caption = "Gravar": .Buttons(11).ToolTipText = "Grava/Altera a Forma de Pagamento atual. [F7]"
                       .Buttons(12).Caption = "Nova": .Buttons(12).ToolTipText = "Limpa os campos para uma nova Forma de Pagamento. [F8]"
                       .Buttons(13).Caption = "Sair": .Buttons(13).ToolTipText = "Sair do Cadastro de Forma de Pagamento. [Esc]"
                  End With
                  
                  With StatusBarShotCut
                       .Panels(1).Text = "F5_Pesquisar": .Panels(1).ToolTipText = "Pesquisa Forma de Pagamento."
                       .Panels(2).Text = "F6_Excluir": .Panels(2).ToolTipText = "Excluir Forma de Pagamento."
                       .Panels(3).Text = "F7_Gravar": .Panels(3).ToolTipText = "Gravar/Alterar o Forma de Pagamento atual."
                       .Panels(4).Text = "F8_Novo": .Panels(4).ToolTipText = "Limpa os campos para uma nova Forma de Pagamento."
                       .Panels(5).Text = "Esc_Sair": .Panels(5).ToolTipText = "Sair do Cadastro de Forma de Pagamento."
                       .Panels(6).ToolTipText = "Forma de Pagamento atual. / Quantidade de Forma de Pagamento."
                  End With
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Faturamento_TabelaFormaDePagamento") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabelaCbo_TipoDeIPI") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewFormaDePagamento = "Select * " & _
                                                   "From Faturamento_TabelaFormaDePagamento " & _
                                                         "Where ((Faturamento_TabelaFormaDePagamento.FlagExclusao)=False) " & _
                                                         "Order By Faturamento_TabelaFormaDePagamento.Descricao"
                                            
        S_Message "Abrindo banco de dados..."
                  Set rstFormaDePagamento = CreateObject("ADODB.RecordSet")
                  Set rstFormaDePagamento.ActiveConnection = CnnConexao
                  rstFormaDePagamento.Open SqlViewFormaDePagamento, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuraçao local..."
                  Let lSave = False: S_Buttom "IO", lSave, Me
                  Let CountControl = 1
                  S_ShotCutKey IniToShowShortcutKeyboardKeys, rstFormaDePagamento.AbsolutePosition, rstFormaDePagamento.RecordCount, Me
                  Let pRecordCountActual = rstFormaDePagamento.RecordCount
                  SListViewFormaDePagamento
        
        S_Message "Posicionamento de registro..."
                  SPosicionamento
        
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
            Exit Sub
                    
errGoForm_Load:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        ''on error Resume Next
        
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
        
        If IniRegisterRecordAny And lSave Then SToSave

        rstFormaDePagamento.Close
        Set rstFormaDePagamento = Nothing
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\GestaoEmpresarial.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewFormaDePagamento_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewFormaDePagamento, ColumnHeader.Index - 1
End Sub

Private Sub ListViewFormaDePagamento_DblClick()
        SViewFormaDePagamento
End Sub

Private Sub ListViewFormaDePagamento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewFormaDePagamento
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

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do FormaDePagamento..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstFormaDePagamento
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_FormaDePagamento=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If
                    
        S_EndOFMessage
End Sub

Private Sub txtFormaDePagamento_Change()
        Let lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtFormaDePagamento_GotFocus()
        With txtFormaDePagamento
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtFormaDePagamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FFormaDePagamento("FormaDePagamento") Then
               With rstFormaDePagamento
                    If .RecordCount > 0 Then .MoveFirst
                    .Find "Descricao='" & txtFormaDePagamento.Text & "'"
                    If Not .EOF Then SToLoad
               End With
            End If
            If IniRegisterFieldLast Then SToSave
        End If
End Sub

Private Sub txtFormaDePagamento_LostFocus()
        txtFormaDePagamento.BackColor = IniColorLostFocus
End Sub
