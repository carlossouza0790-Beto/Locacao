VERSION 5.00
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form Movimento_TelemarketingAgendamentoPorCliente 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Agendamento Por Telemarketing"
   ClientHeight    =   8670
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10965
   Icon            =   "Movimento_TelemarketingAgendamentoPorCliente.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8670
   ScaleWidth      =   10965
   Begin VB.Frame FrameAgenda 
      Height          =   7815
      Left            =   0
      TabIndex        =   0
      Top             =   840
      Width           =   10935
      Begin SimpleCombo.Combo ComOperador 
         Height          =   315
         Left            =   2160
         TabIndex        =   1
         Top             =   240
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   556
         AutoDropDown    =   0   'False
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
      Begin SimpleCombo.Combo ComboClienteInicial 
         Height          =   315
         Left            =   2160
         TabIndex        =   4
         Top             =   720
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   556
         AutoDropDown    =   0   'False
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
      Begin SimpleCombo.Combo ComboClienteFinal 
         Height          =   315
         Left            =   2160
         TabIndex        =   6
         Top             =   1080
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   556
         AutoDropDown    =   0   'False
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
      Begin MSComctlLib.ListView ListViewClientes 
         Height          =   6255
         Left            =   0
         TabIndex        =   8
         Top             =   1560
         Width           =   10815
         _ExtentX        =   19076
         _ExtentY        =   11033
         View            =   3
         LabelEdit       =   1
         MultiSelect     =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         AllowReorder    =   -1  'True
         Checkboxes      =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         HotTracking     =   -1  'True
         HoverSelection  =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   16777215
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin VB.Label LabelOperacao 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telemarketing Final :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   240
         Index           =   1
         Left            =   120
         TabIndex        =   7
         Top             =   1080
         Width           =   1875
      End
      Begin VB.Label LabelOperacao 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telemarketing Inicial:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   240
         Index           =   0
         Left            =   120
         TabIndex        =   5
         Top             =   720
         Width           =   1905
      End
      Begin VB.Label LabelOperacao 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Vendedor(a):"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   240
         Index           =   8
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   1185
      End
   End
   Begin MSComctlLib.ImageList imaCooperativa 
      Left            =   3480
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Movimento_TelemarketingAgendamentoPorCliente.frx":5602
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Movimento_TelemarketingAgendamentoPorCliente.frx":5A56
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Movimento_TelemarketingAgendamentoPorCliente.frx":68A8
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar tooButtom 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   10965
      _ExtentX        =   19341
      _ExtentY        =   1482
      ButtonWidth     =   1376
      ButtonHeight    =   1429
      Wrappable       =   0   'False
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaCooperativa"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Agendar"
            Key             =   "keyAgendamento"
            Object.ToolTipText     =   "Gravar Agendamento "
            ImageIndex      =   2
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.ToolTipText     =   "Sair do Agendamento"
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Sair"
            Key             =   "KeySair"
            Object.ToolTipText     =   "Sair do Agendamento"
            ImageIndex      =   3
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "Movimento_TelemarketingAgendamentoPorCliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstTelemarketing As New ADODB.Recordset
Dim rstAgendamento As New ADODB.Recordset
Dim SqlViewTelemarketing As String
Dim SqlViewAgendamento As String
Dim LiClientesID As ListItem

Private Sub SMarcarClientes()
        Dim CountForColor As Integer
        Dim ColorCurrent As String

        With ListViewClientes
             If .ListItems.Count = 0 Then
                S_ErroBox "Não foi selecionado nenhum Cliente.", _
                          "Selecione um Cliente para iniciar Agendamento.", _
                          "Validação de Cliente."
                Exit Sub
             End If
             
             Let ColorCurrent = .BackColor
             If .SelectedItem.Checked Then
                .SelectedItem.Checked = False
                .Refresh

                For CountForColor = 1 To .SelectedItem.ListSubItems.Count
                    .SelectedItem.ListSubItems.Item(CountForColor).ForeColor = vbBlack
                    .SelectedItem.ListSubItems.Item(CountForColor).Bold = False
                Next
             Else
                .SelectedItem.Checked = True
                .Refresh
                For CountForColor = 1 To .SelectedItem.ListSubItems.Count
                    .SelectedItem.ListSubItems.Item(CountForColor).ForeColor = vbRed
                    .SelectedItem.ListSubItems.Item(CountForColor).Bold = True
                Next
           End If
        End With
End Sub

Private Sub SToAgendamento()

        If MsgBox("Confirma Agendamento destes Clientes ?", _
                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                       "Pedido de Gravação...") = vbNo Then GoTo GoSToSave


            Dim rstAgendamentoAutomatico As New ADODB.Recordset
            Dim cmdAgendamentoAutomatico As New ADODB.Command
            
           Let SqlViewAgendamento = "Select * From  Movimento_TelemarketingAgendamento " & _
                                    "Where Movimento_TelemarketingAgendamento.FlagExclusao =False"
           rstAgendamento.Open SqlViewAgendamento, CnnConexao, adOpenKeyset, adCmdTable
                            
           Dim CountPrimeiroTipado As Integer
           For CountPrimeiroTipado = 1 To ListViewClientes.ListItems.Count
               If ListViewClientes.ListItems(CountPrimeiroTipado).Checked Then
                    With rstAgendamento
                        .AddNew
                        !DataAviso = Date
                        !ID_Operador = ComOperador.id
                        !ID_Cliente = ListViewClientes.ListItems(CountPrimeiroTipado).Text
                        !Descricao = "Agendamento de Clientes"
                        !Atendido = False
                        !DataCadastro = Date
                        .Update
                    End With
                End If
           Next
           rstAgendamento.Close
           MsgBox "Agendamento Concluido Com Sucesso...", vbExclamation, "Atualização"
           ComOperador.id = 0
           ComboClienteInicial.id = 0
           ComboClienteFinal.id = 0
           SHeaderAgenda
           ComOperador.SetFocus
GoSToSave:
        S_EndOFMessage
End Sub

Private Sub SToExit()
          'rstTelemarketing.Close
          Unload Me
End Sub

Private Sub ComboClienteFinal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then CarregarTelemarketing
End Sub

Private Sub ComboClienteInicial_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboClienteFinal.SetFocus
End Sub

Private Sub ComOperador_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboClienteInicial.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()

        S_Message "Acionando Janela de Telemarketing..."
        
        S_CentralizaWin HBSLoc, Me, 800
        If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
        DoEvents
        Show
        
        Let SqlViewTelemarketing = "Select * From  Movimento_TelemarketingAgendamento " & _
                                   "Where Movimento_TelemarketingAgendamento.FlagExclusao =False"
        rstTelemarketing.Open SqlViewTelemarketing, CnnConexao, adOpenKeyset, adCmdTable
        
        SHeaderAgenda
        SCombos
        ComOperador.SetFocus
        S_EndOFMessage
        Exit Sub
End Sub

Private Sub Form_Unload(Cancel As Integer)
     On Error GoTo errFormUnload
     rstTelemarketing.Close
errFormUnload:
     S_EndOFMessage
End Sub


Private Sub ListViewClientes_Click()
        SMarcarClientes
End Sub

Private Sub ListViewClientes_KeyUp(KeyCode As Integer, Shift As Integer)
        If KeyCode = vbKeySpace Then
           S_ErroBox "Operação Errada...", _
                     "Usuário está usando a tecla ESPAÇO para SELECIONAR, queira usar a tecla ENTER...", _
                     "Validação de Teclas..."
           ListViewClientes.SetFocus
        End If

End Sub

Private Sub tooButtom_ButtonClick(ByVal Button As MSComctlLib.Button)
          Select Case Button.Key
                   Case "KeySair": SToExit
                   Case "keyAgendamento": SToAgendamento
          End Select
End Sub


Private Sub SCombos()

        Dim SqlViewCombos As String
        Dim rstCombos As New ADODB.Recordset
     
        rstCombos.Open "Pesquisa_Vendedores", CnnConexao, adOpenKeyset, adCmdTable
        With rstCombos
             If .RecordCount > 0 Then
                .MoveLast
                .MoveFirst
                ComOperador.DataArray = .GetRows(.RecordCount)
             Else
                ComOperador.DataArray = Empty
             End If
             .Close
        End With
        
        rstCombos.Open "Pesquisa_Telemarketing", CnnConexao, adOpenKeyset, adCmdTable
        With rstCombos
             If .RecordCount > 0 Then
                .MoveLast
                .MoveFirst
                ComboClienteInicial.DataArray = .GetRows(.RecordCount)
             Else
                ComboClienteInicial.DataArray = Empty
             End If
             .Close
             Set rstCombos = Nothing
        End With
        
        rstCombos.Open "Pesquisa_Telemarketing", CnnConexao, adOpenKeyset, adCmdTable
        With rstCombos
             If .RecordCount > 0 Then
                .MoveLast
                .MoveFirst
                ComboClienteFinal.DataArray = .GetRows(.RecordCount)
             Else
                ComboClienteFinal.DataArray = Empty
             End If
             .Close
             Set rstCombos = Nothing
        End With
        
End Sub

Private Function CarregarTelemarketing()
        
        Dim rstClientesAgenda As New ADODB.Recordset
        Dim SqlViewTelemarketing As String
        
        Let SqlViewTelemarketing = "Select ID_Telemarketing, Nome From  Cadastro_Telemarketing " & _
                              "Where Cadastro_Telemarketing.FlagExclusao =False " & _
                              "and Cadastro_Telemarketing.Nome >= '" & ComboClienteInicial.Text & "' " & _
                              "and Cadastro_Telemarketing.Nome <= '" & ComboClienteFinal.Text & "' " & _
                              "Order By Cadastro_Telemarketing.Nome"
        rstClientesAgenda.Open SqlViewTelemarketing, CnnConexao, adOpenKeyset, adCmdTable
        SHeaderAgenda
        With rstClientesAgenda
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                 Do While Not .EOF
                         Set LiClientesID = ListViewClientes.ListItems.Add(, "ID" & Str(!ID_Telemarketing), !ID_Telemarketing)
                         LiClientesID.SubItems(1) = !ID_Telemarketing
                         LiClientesID.SubItems(2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                         .MoveNext
                Loop
                .Close
                Set rstClientesAgenda = Nothing
             End If
        End With

End Function


Private Sub SHeaderAgenda()

       With ListViewClientes
             .ColumnHeaders.Clear
             .ListItems.Clear
             .ColumnHeaders.Add , , "ID", 0
             .ColumnHeaders.Add , , "ID", 500
             .ColumnHeaders.Add , , "Cliente", 8700, lvwColumnLeft
        End With
End Sub




