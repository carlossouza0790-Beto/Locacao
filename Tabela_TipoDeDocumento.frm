VERSION 5.00
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form TabelaTipoDeDocumento 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Tabela Tipo de Documento"
   ClientHeight    =   5910
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9825
   Icon            =   "Tabela_TipoDeDocumento.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   5910
   ScaleWidth      =   9825
   Begin VB.Frame FrameFormaDePagamento 
      Height          =   4695
      Index           =   0
      Left            =   60
      TabIndex        =   4
      Top             =   840
      Width           =   9735
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         BackColor       =   &H0000C0C0&
         Height          =   300
         Index           =   1
         Left            =   9120
         Picture         =   "Tabela_TipoDeDocumento.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   600
         Width           =   375
      End
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         BackColor       =   &H0000C0C0&
         Height          =   300
         Index           =   0
         Left            =   4440
         Picture         =   "Tabela_TipoDeDocumento.frx":09B4
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   600
         Width           =   375
      End
      Begin SimpleCombo.Combo ComboDataVencimento 
         Height          =   315
         Left            =   6840
         TabIndex        =   2
         ToolTipText     =   "Uma data caindo num feriado ou final de semana o que deve ser feito."
         Top             =   600
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         AutoDropDown    =   -1  'True
         BeginProperty ComboFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ListComboWidth  =   0
      End
      Begin SimpleCombo.Combo ComboTipoDocumento 
         Height          =   315
         Left            =   2160
         TabIndex        =   1
         ToolTipText     =   "Tipo de documento, contas a pagar ou a receber."
         Top             =   600
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         AutoDropDown    =   -1  'True
         BeginProperty ComboFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ListComboWidth  =   0
      End
      Begin VB.TextBox txtIDTipoDocumento 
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
         TabIndex        =   7
         Top             =   960
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2160
         MaxLength       =   10
         TabIndex        =   0
         ToolTipText     =   "Informe o código da Classificação Fiscal."
         Top             =   240
         Width           =   1455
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
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   0
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   5
         Top             =   1800
         Visible         =   0   'False
         Width           =   975
      End
      Begin MSComctlLib.ListView ListViewTipoDocumento 
         Height          =   3615
         Left            =   2160
         TabIndex        =   3
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   960
         Width           =   7455
         _ExtentX        =   13150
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
         Caption         =   "Data de Vencimento:"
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
         Left            =   4920
         TabIndex        =   12
         ToolTipText     =   "Informe a forma de pagamento (seprados por barra)."
         Top             =   630
         Width           =   1875
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Documento:"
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
         Left            =   255
         TabIndex        =   11
         ToolTipText     =   "Informe a forma de pagamento (seprados por barra)."
         Top             =   630
         Width           =   1830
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
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   0
         Left            =   1260
         TabIndex        =   8
         ToolTipText     =   "Descrição por extenso da FormaDePagamento..."
         Top             =   270
         Width           =   825
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   9240
         Picture         =   "Tabela_TipoDeDocumento.frx":0A9E
         Top             =   120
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
            Picture         =   "Tabela_TipoDeDocumento.frx":1368
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoDeDocumento.frx":17BC
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoDeDocumento.frx":7A64
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoDeDocumento.frx":7EB8
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoDeDocumento.frx":9FF4
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoDeDocumento.frx":A8D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoDeDocumento.frx":AD24
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoDeDocumento.frx":B178
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoDeDocumento.frx":B5CC
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_TipoDeDocumento.frx":BA20
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   9825
      _ExtentX        =   17330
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
      TabIndex        =   10
      Top             =   5535
      Width           =   9825
      _ExtentX        =   17330
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_TipoDeDocumento.frx":11644
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nas Condições de Pagamento.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_TipoDeDocumento.frx":11F20
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir uma Condição de Pagamento.  [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_TipoDeDocumento.frx":1405C
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar uma Condição de Pagamento.  [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tabela_TipoDeDocumento.frx":144B0
            Text            =   "F8_Incluir"
            TextSave        =   "F8_Incluir"
            Object.ToolTipText     =   "Limpar os campos para uma nova Condição de Pagamento.  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Tabela_TipoDeDocumento.frx":1A758
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair da (Tabela) Condições de Pagamento.  [ESC]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   4410
            MinWidth        =   4410
            Picture         =   "Tabela_TipoDeDocumento.frx":1ABAC
            Object.ToolTipText     =   "Condição de Pagamento atual. / Quantidade de Condições de Pagamento."
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "TabelaTipoDeDocumento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstTipoDocumento As New ADODB.Recordset
Dim SqlViewTipoDocumento As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiTipoDocumentoID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SToKeyPress()
        Select Case Screen.ActiveControl.Name
               Case "ComboTipoDocumento": butTable(0).Value = True
               Case "ComboDataVencimento": butTable(1).Value = True
        End Select
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstTipoDocumento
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
          S_Reports "rptFIN_TabelaTipoDeDocumento.rpt", "Tabela_TipoDeDocumento", cOpcaoDireta, IIf(Trim(txtIDTipoDocumento.Text) = vbNullString, 0, txtIDTipoDocumento.Text)
          S_EndOFMessage
End Sub

Private Sub SViewTipoDocumento()
        Dim Criterio As String
        
        With ListViewTipoDocumento
            Let Criterio = "ID_TipoDeDocumento=" & Trim(Mid((.SelectedItem.Key), 4, Len(.SelectedItem.Key) - 3))
        End With
        
        With rstTipoDocumento
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SListViewTipoDocumento()
        S_Message "Carregando Consulta..."
                  Dim rstListViewTipoDocumento As New ADODB.Recordset
                  Dim SqlViewListViewTipoDocumento As String
                  
                  Let SqlViewListViewTipoDocumento = "SPListView_TabelaTipoDocumento"
                  Set rstListViewTipoDocumento = CreateObject("ADODB.RecordSet")
                  Set rstListViewTipoDocumento.ActiveConnection = CnnConexao
                  rstListViewTipoDocumento.Open SqlViewListViewTipoDocumento, , adOpenForwardOnly, adLockReadOnly
                  
        S_Message "Carga de registro..."
                  ListViewTipoDocumento.ListItems.Clear
                  With rstListViewTipoDocumento
                       S_ShotCutKey IniToShowBarOfShortcut, .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiTipoDocumentoID = ListViewTipoDocumento.ListItems.Add(, "ID" & Str(!ID_TipoDeDocumento), !ID_TipoDeDocumento)
                                   LiTipoDocumentoID.SubItems(1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                   LiTipoDocumentoID.SubItems(2) = IIf(IsNull(!Tipo), vbNullString, !Tipo)
                                   LiTipoDocumentoID.SubItems(3) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                   
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewTipoDocumento.Close
        Set rstListViewTipoDocumento = Nothing
        S_ListViewColor Me, ListViewTipoDocumento, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
         If F_MoveRegister(rstTipoDocumento, MOVE_FIRST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToPreviousRegister()
         If F_MoveRegister(rstTipoDocumento, MOVE_PREVIOUS, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToNextRegister()
         If F_MoveRegister(rstTipoDocumento, MOVE_NEXT, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToLastRegister()
         If F_MoveRegister(rstTipoDocumento, MOVE_LAST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
               .PassVarWhoParameters = "Tabela_TipoDeDocumento|ID_TipoDeDocumento/Codigo|ID_TipoDeDocumento/Código|0|2"
               .PassVarWhoField = "txtIDTipoDocumento"
               .PassVarWhoForm = Me.Name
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

        If Trim(txtIDTipoDocumento.Text) = vbNullString Then
           S_ErroBox "Sem Tipo de Documento ativa...", _
                     "Para poder excluir é necessário que o Tipo de Documento esteja ativo em tela.", _
                     "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If
                    
        If MsgBox("Deseja realmente Excluir este Tipo de Documento ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
                    
        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Tabela_TipoDeDocumento", txtIDTipoDocumento.Text, "TipoDocumento") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewTipoDocumento
                    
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
                    If Not FTipoDocumento("TipoDocumento") Then Exit Sub
                    
        S_Message "Gravando..."
                    With rstTipoDocumento
                           If Trim(txtIDTipoDocumento.Text) = vbNullString Then
                               .AddNew
                           Else
                                .Find "ID_TipoDocumento=" & txtIDTipoDocumento.Text, , adSearchBackward
                                If Not rstTipoDocumento.EOF Then
                                   If MsgBox("Tipo de Documento já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                Else
                                    .AddNew
                                End If
                            End If
                    
                            !Codigo = IIf(Trim(txtCodigo.Text) = vbNullString, Null, txtCodigo.Text)
                            !ID_Tipo = ComboTipoDocumento.ID
                            !ID_DataVencimento = ComboDataVencimento.ID
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update
                            
                            SPosicionamento
                   End With
                   
        SListViewTipoDocumento
        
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
           'on error GoTo 0
        Else
           'on error GoTo errGoSToNew
        End If
        
        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                             If TypeOf Controles Is Combo Then Controles.ID = 0
                        Next
                        txtCodigo.SetFocus
        
        Let lSave = False: S_Buttom "IO", lSave, Me
        Let pRecordCountActual = rstTipoDocumento.RecordCount
        S_ShotCutKey IniToShowBarOfShortcut, rstTipoDocumento.AbsolutePosition, rstTipoDocumento.RecordCount, Me
        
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
              'on error GoTo 0
           Else
              'on error GoTo errGoSToLoad
           End If
        
        SToNew
        
        With rstTipoDocumento
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
                          txtIDTipoDocumento.Text = !ID_TipoDeDocumento
                          txtCodigo.Text = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                          ComboTipoDocumento.ID = IIf(IsNull(!ID_Tipo), 0, !ID_Tipo)
                          ComboDataVencimento.ID = IIf(IsNull(!ID_DataVencimento), 0, !ID_DataVencimento)
                               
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

Private Function FTipoDocumento(Aba As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "Codigo"
                    If Trim(txtCodigo.Text) = vbNullString Then
                       S_ErroBox "O Código do Tipo de documento não foi preenchido...", _
                                 "Informe o código do Tipo de Documento.", _
                                 "Validação de Campo - Código."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case Aba
                  Case "Codigo": txtCodigo.SetFocus
           End Select
        End If
        
        FTipoDocumento = Flag
        S_EndOFMessage
End Function

Private Sub ComboTipoDeIPI_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then SToSave
        End If
End Sub

Private Sub butTable_Click(Index As Integer)
        With ToolsSensitiveSearch
             Select Case Index
                    Case 0
                        .PassVarWhoParameters = "SystemTabelaCbo_TipoDeDocumento|ID_TipoDocumento/Descricao|ID_TipoDocumento/Descrição|0|2"
                        .PassVarWhoField = "ComboTipoDocumento"
                    Case 1
                        .PassVarWhoParameters = "SystemTabelaCbo_DataVencimento|ID_DataVencimento/Descricao|ID_DataVencimento/Descrição|0|2"
                        .PassVarWhoField = "ComboDataVencimento"
              End Select
              .PassVarWhoForm = Me.Name
              .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub ComboDataVencimento_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub ComboDataVencimento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then SToSave
        End If
End Sub

Private Sub ComboTipoDocumento_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub ComboTipoDocumento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboDataVencimento.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
                  Case vbKeyF3: SToKeyPress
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
                                    Case 0: txtCodigo.SetFocus
                                    Case 1: ListViewTipoDocumento.SetFocus
                                    Case Else
                                           Let CountControl = 0
                                           txtCodigo.SetFocus
                          End Select
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoForm_Load
        End If
        
        S_Message "Janela da Tabela de Forma de Pagamento..."
                  Let VersaoWin = "V1.0.0.1 - Tabela de Tipo de Documentos"
                  S_CenterFormsSon HBSLoc, Me, 800
                  If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                  Me.Caption = VersaoWin
                  Show
        
        S_Message "Configurar os botões"
                  With ToolBarMenu
                       .Buttons(1).Caption = "Primeiro": .Buttons(1).ToolTipText = "Navegar para a Primeiro Tipo de Documento. [Shift + PageUp]"
                       .Buttons(2).Caption = "Anterior": .Buttons(2).ToolTipText = "Navegar para o Tipo de Documento Anterior. [Shift + Home]"
                       .Buttons(3).Caption = "Próximo": .Buttons(3).ToolTipText = "Navegar para o Próximo Tipo de Documento. [Shift + End]"
                       .Buttons(4).Caption = "Último": .Buttons(4).ToolTipText = "Navegar para o Último Tipo de Documento. [Shift + PageDown]"
                       
                       .Buttons(6).Caption = "Relatório": .Buttons(6).ToolTipText = "Listagem de todos os Tipos de Documento. [F4]"
                       .Buttons(8).Caption = "Pesquisa": .Buttons(8).ToolTipText = "Pesquisa Tipo de Documento. [F5]"
                       .Buttons(10).Caption = "Excluir": .Buttons(10).ToolTipText = "Excluir o Tipo de Documento. [F6]"
                       .Buttons(11).Caption = "Gravar": .Buttons(11).ToolTipText = "Grava/Altera o Tipo de Documento atual. [F7]"
                       .Buttons(12).Caption = "Novo": .Buttons(12).ToolTipText = "Limpa os campos para um novo Tipo de Documento. [F8]"
                       .Buttons(13).Caption = "Sair": .Buttons(13).ToolTipText = "Sair do Cadastro de Tipo de Documento. [Esc]"
                  End With
                  
                  With StatusBarShotCut
                       .Panels(1).Text = "F5_Pesquisar": .Panels(1).ToolTipText = "Pesquisa Tipo de Documento."
                       .Panels(2).Text = "F6_Excluir": .Panels(2).ToolTipText = "Excluir Tipo de Documento."
                       .Panels(3).Text = "F7_Gravar": .Panels(3).ToolTipText = "Gravar/Alterar o Tipo de Documento atual."
                       .Panels(4).Text = "F8_Novo": .Panels(4).ToolTipText = "Limpa os campos para um novo Tipo de Documento."
                       .Panels(5).Text = "Esc_Sair": .Panels(5).ToolTipText = "Sair do Cadastro do Tipo de Documento."
                       .Panels(6).ToolTipText = "Tipo de Documento atual. / Quantidade de Tipos de Documento."
                  End With
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Tabela_TipoDeDocumento") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabelaCbo_DataVencimento") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabelaCbo_TipoDeDocumento") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewTipoDocumento = "Select * " & _
                                             "From Tabela_TipoDeDocumento " & _
                                             "Where ((Tabela_TipoDeDocumento.FlagExclusao)=False) " & _
                                                   "Order By Tabela_TipoDeDocumento.Codigo"
                                            
        S_Message "Carregando combo..."
                  Dim rstComboTipo As New ADODB.Recordset
                  Dim SqlViewTipo As String
                  
                  Let SqlViewTipo = "SystemTabelaCbo_TipoDeDocumento"
                  Set rstComboTipo = CreateObject("ADODB.RecordSet")
                  Set rstComboTipo.ActiveConnection = CnnConexao
                  rstComboTipo.Open SqlViewTipo, , adOpenForwardOnly, adLockReadOnly
                  With rstComboTipo
                       If .RecordCount > 0 Then .MoveFirst
                       ComboTipoDocumento.DataArray = .GetRows(.RecordCount)
                       .Close
                       Set rstComboTipo = Nothing
                  End With
                  
                  'Data de Vencimento
                  Dim rstComboDataVencimento As New ADODB.Recordset
                  Dim SqlViewDataVencimento As String
                  
                  Let SqlViewDataVencimento = "SystemTabelaCbo_DataVencimento"
                  Set rstComboDataVencimento = CreateObject("ADODB.RecordSet")
                  Set rstComboDataVencimento.ActiveConnection = CnnConexao
                  rstComboDataVencimento.Open SqlViewDataVencimento, , adOpenForwardOnly, adLockReadOnly
                  With rstComboDataVencimento
                       If .RecordCount > 0 Then
                          .MoveFirst
                          ComboDataVencimento.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstComboDataVencimento = Nothing
                  End With
                                            
        S_Message "Abrindo banco de dados..."
                  Set rstTipoDocumento = CreateObject("ADODB.RecordSet")
                  Set rstTipoDocumento.ActiveConnection = CnnConexao
                  rstTipoDocumento.Open SqlViewTipoDocumento, , adOpenKeyset, adCmdTable
                  
        S_Message "Cria o cabecalho..."
                    With ListViewTipoDocumento
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Código", 800, lvwColumnRight
                           .ColumnHeaders.Add , , "Tipo", 2000, lvwColumnLeft
                           .ColumnHeaders.Add , , "Data Vencimento", 2000, lvwColumnLeft
                     End With
                     
        S_Message "Configuraçao local..."
                  Let lSave = False: S_Buttom "IO", lSave, Me
                  Let CountControl = 1
                  S_ShotCutKey IniToShowShortcutKeyboardKeys, rstTipoDocumento.AbsolutePosition, rstTipoDocumento.RecordCount, Me
                  Let pRecordCountActual = rstTipoDocumento.RecordCount
                  SListViewTipoDocumento
        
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

        rstTipoDocumento.Close
        Set rstTipoDocumento = Nothing
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewTipoDocumento_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewTipoDocumento, ColumnHeader.Index - 1
End Sub

Private Sub ListViewTipoDocumento_DblClick()
        SViewTipoDocumento
End Sub

Private Sub ListViewTipoDocumento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewTipoDocumento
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
        S_Message "Ativando auto busca pelo ID do TipoDocumento..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstTipoDocumento
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_TipoDocumento=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If
                    
        S_EndOFMessage
End Sub

Private Sub TxtCodigo_Change()
        Let lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtCodigo_GotFocus()
        With txtCodigo
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FTipoDocumento("Codigo") Then
               With rstTipoDocumento
                    If .RecordCount > 0 Then .MoveFirst
                    .Find "Codigo='" & txtCodigo.Text & "'"
                    If Not .EOF Then SToLoad
               End With
            End If
            ComboTipoDocumento.SetFocus
        End If
End Sub

Private Sub txtCodigo_LostFocus()
        txtCodigo.BackColor = IniColorLostFocus
End Sub


