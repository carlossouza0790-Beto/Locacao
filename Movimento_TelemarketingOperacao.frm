VERSION 5.00
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form MovimentoTelemarketingOperacao 
   Caption         =   "Janela de Operação:"
   ClientHeight    =   8460
   ClientLeft      =   120
   ClientTop       =   405
   ClientWidth     =   15825
   Icon            =   "Movimento_TelemarketingOperacao.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   8460
   ScaleWidth      =   15825
   Begin VB.Frame Frame1 
      Caption         =   "Agendamento"
      ForeColor       =   &H00C00000&
      Height          =   2895
      Left            =   7560
      TabIndex        =   19
      Top             =   840
      Width           =   6135
      Begin VB.TextBox TxtDescricaoAviso 
         BackColor       =   &H00FFFFFF&
         Height          =   765
         Left            =   120
         MaxLength       =   255
         TabIndex        =   22
         Top             =   1200
         Width           =   5895
      End
      Begin rdActiveDate.ActiveDate ActDataAviso 
         Height          =   315
         Left            =   120
         TabIndex        =   20
         Top             =   480
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FontName        =   "MS Sans Serif"
         FontSize        =   8,25
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   1
         Left            =   3120
         TabIndex        =   26
         ToolTipText     =   "Gravar ou Alterar um Fornecedor."
         Top             =   2040
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Agendar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Movimento_TelemarketingOperacao.frx":548A
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   2
         Left            =   4680
         TabIndex        =   27
         ToolTipText     =   "Sair do cadastro de Fornecedores"
         Top             =   2040
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Sair          "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Movimento_TelemarketingOperacao.frx":5615
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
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
         Left            =   120
         TabIndex        =   23
         Top             =   960
         Width           =   930
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data:"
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
         Left            =   120
         TabIndex        =   21
         Top             =   240
         Width           =   480
      End
   End
   Begin VB.Frame FrameTelemarketingOperacao 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808000&
      Height          =   7335
      Left            =   0
      TabIndex        =   6
      Top             =   840
      Width           =   7455
      Begin VB.TextBox TxtContato 
         BackColor       =   &H00E0E0E0&
         Height          =   325
         Left            =   120
         MaxLength       =   50
         TabIndex        =   25
         Top             =   1680
         Width           =   3495
      End
      Begin VB.TextBox txtAutomatico 
         BackColor       =   &H000000C0&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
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
         Left            =   6840
         MaxLength       =   20
         TabIndex        =   16
         Top             =   0
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.ComboBox ComResultado 
         Height          =   315
         Left            =   4800
         TabIndex        =   3
         Top             =   6360
         Width           =   2535
      End
      Begin VB.TextBox txtTelefones 
         BackColor       =   &H00E0E0E0&
         Height          =   325
         Left            =   3600
         MaxLength       =   50
         TabIndex        =   7
         Top             =   1680
         Width           =   3735
      End
      Begin VB.TextBox txtDialogo 
         BackColor       =   &H00FFFFFF&
         Height          =   765
         Left            =   120
         MaxLength       =   600
         MultiLine       =   -1  'True
         TabIndex        =   2
         ToolTipText     =   "Informar o dialogo com o cliente."
         Top             =   5280
         Width           =   7215
      End
      Begin SimpleCombo.Combo ComCliente 
         Height          =   315
         Left            =   120
         TabIndex        =   1
         Top             =   1080
         Width           =   7215
         _ExtentX        =   12726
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
      Begin SimpleCombo.Combo ComOperador 
         Height          =   315
         Left            =   120
         TabIndex        =   0
         Top             =   480
         Width           =   7215
         _ExtentX        =   12726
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
      Begin MSComctlLib.ListView ListViewTelemarketing 
         Height          =   2535
         Left            =   0
         TabIndex        =   18
         Top             =   2520
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   4471
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin SimpleCombo.Combo ComMotivo 
         Height          =   315
         Left            =   120
         TabIndex        =   4
         Top             =   6840
         Width           =   7215
         _ExtentX        =   12726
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
      Begin VB.Label LabelOperacao 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefones:"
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
         Index           =   9
         Left            =   3600
         TabIndex        =   24
         Top             =   1440
         Width           =   960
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
         TabIndex        =   17
         Top             =   240
         Width           =   1185
      End
      Begin VB.Label LabelOperacao 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Motivo:"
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
         Index           =   7
         Left            =   120
         TabIndex        =   15
         Top             =   6480
         Width           =   645
      End
      Begin VB.Label LabelOperacao 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome do Telemarketing"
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
         TabIndex        =   13
         Top             =   840
         Width           =   2190
      End
      Begin VB.Label LabelOperacao 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contato:"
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
         TabIndex        =   12
         Top             =   1440
         Width           =   735
      End
      Begin VB.Label LabelOperacao 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data da Operação:"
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
         Index           =   2
         Left            =   120
         TabIndex        =   11
         Top             =   2040
         Width           =   7005
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   7440
         Y1              =   2280
         Y2              =   2280
      End
      Begin VB.Label LabelOperacao 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Histórico do dialogo:"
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
         Index           =   3
         Left            =   120
         TabIndex        =   10
         Top             =   2280
         Width           =   1860
      End
      Begin VB.Label LabelOperacao 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Linha de dialogo:                             (Pressione TAB para sair do campo de diálogo.)      "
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
         Index           =   4
         Left            =   120
         TabIndex        =   9
         Top             =   5040
         Width           =   7470
      End
      Begin VB.Label LabelOperacao 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Resultante:"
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
         Index           =   5
         Left            =   4800
         TabIndex        =   8
         Top             =   6120
         Width           =   1005
      End
   End
   Begin MSComctlLib.ImageList imaCooperativa 
      Left            =   6720
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   8
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Movimento_TelemarketingOperacao.frx":5809
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Movimento_TelemarketingOperacao.frx":5C5D
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Movimento_TelemarketingOperacao.frx":7975
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Movimento_TelemarketingOperacao.frx":9651
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Movimento_TelemarketingOperacao.frx":A4A5
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Movimento_TelemarketingOperacao.frx":A8F7
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Movimento_TelemarketingOperacao.frx":B1D9
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Movimento_TelemarketingOperacao.frx":D98B
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar tooButtom 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   15825
      _ExtentX        =   27914
      _ExtentY        =   1482
      ButtonWidth     =   1376
      ButtonHeight    =   1429
      Wrappable       =   0   'False
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaCooperativa"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   8
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Caption         =   "Notificar"
            Key             =   "keyNotificar"
            Object.ToolTipText     =   "Notificar Supervisor"
            ImageIndex      =   7
            Object.Width           =   1e-4
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Agendar"
            Key             =   "keyAgendar"
            Object.ToolTipText     =   "Agendar Novos Contatos"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Ativar"
            Key             =   "keyAtivarCliente"
            Object.ToolTipText     =   "Ativar Cliente para Faturamento"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Gravar"
            Key             =   "keyGravar"
            Object.ToolTipText     =   "Gravar Contato"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Novo"
            Key             =   "keyNovo"
            Object.ToolTipText     =   "Novo Lançamento"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "&Sair"
            Key             =   "keyExit"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.Label LabelOperacao 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Resultante:"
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
      Index           =   6
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   1005
   End
End
Attribute VB_Name = "MovimentoTelemarketingOperacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstTelemarketing As New ADODB.Recordset
Dim rstAgendamento As New ADODB.Recordset
Dim SqlViewAgendamento As String
Dim rstClientes  As New ADODB.Recordset
Dim SqlViewTelemarketing As String
Dim SqlViewClientes As String
Dim LiTelemarketingID As ListItem

Private Sub SToExit()
          rstTelemarketing.Close
          Unload Me
          'Unload MovimentoTelemarketingCliente
          'Unload MovimentoTelemarketingOperacao
End Sub

Private Sub SToNew()
      
       txtAutomatico.Text = vbNullString
       ComOperador.id = 0
       ComCliente.id = 0
       TxtContato.Text = vbNullString
       txtTelefones.Text = vbNullString
       txtDialogo.Text = vbNullString
       ComResultado.Text = vbNullString
       ComMotivo.id = 0
       ListViewTelemarketing.ListItems.Clear
       ComOperador.SetFocus
       
End Sub
Private Sub StoSaveAgendamento()
   Dim a As Integer
        Dim IDClienteE As Long
        Dim xContaVendas As Integer
        Dim Alterou As Boolean
        
        Let SqlViewAgendamento = "Select * From  Movimento_TelemarketingAgendamento " & _
                                   "Where Movimento_TelemarketingAgendamento.FlagExclusao =False"
        rstAgendamento.Open SqlViewAgendamento, CnnConexao, adOpenKeyset, adCmdTable
        S_Message "Consistindo os dados para gravação..."
                        If Not FTelemarketing("Operador", 0) Then Exit Sub
                        If Not FTelemarketing("Cliente", 0) Then Exit Sub
                        
        S_Message "Gravando..."
                     With rstAgendamento
                        If Trim(txtAutomatico.Text) = vbNullString Then
                           .AddNew
                        Else
                           If .RecordCount > 0 Then .MoveFirst
                           .Find "ID_TelemarketingAgendamento =" & txtAutomatico.Text
                           If Not .EOF Then
                              If MsgBox("Este Lançamento já existe. Deseja altera-lo ?", _
                                            vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                                            "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                               Alterou = True
                            Else
                               .AddNew
                            End If
                        End If
                        !DataAviso = ActDataAviso.Text
                        !ID_Operador = ComOperador.id
                        !ID_Cliente = ComCliente.id
                        !Descricao = IIf(TxtDescricaoAviso.Text = vbNullString, Null, TxtDescricaoAviso.Text)
                        !DataCadastro = Date
                        .Update
                        .Close
                        Set rstAgendamento = Nothing
                   End With
                   MsgBox "Agendamento feito com sucesso...", vbOKOnly, "Agendamento Telemarketing"
                   Me.Width = 7650
                   S_CentralizaWin HBSLoc, Me, 800
                   SToNew
                   ComOperador.SetFocus
GoSToSave:
          S_EndOFMessage
End Sub

Private Sub SToSave()

        Dim a As Integer
        Dim IDClienteE As Long
        Dim xContaVendas As Integer
        Dim Alterou As Boolean
        
        S_Message "Consistindo dos dados para gravação..."
                        If Not FTelemarketing("Operador", 0) Then Exit Sub
                        If Not FTelemarketing("Cliente", 0) Then Exit Sub
                        If Not FTelemarketing("Dialogo", 0) Then Exit Sub
                        If Not FTelemarketing("Resultado", 0) Then Exit Sub
                        If Not FTelemarketing("Motivo", 0) Then Exit Sub
                        
        S_Message "Gravando..."
                     With rstTelemarketing
                        If Trim(txtAutomatico.Text) = vbNullString Then
                           .AddNew
                        Else
                           If .RecordCount > 0 Then .MoveFirst
                           .Find "ID_Telemarketing =" & txtAutomatico.Text
                           If Not .EOF Then
                              If MsgBox("Este lançamento já existe. Deseja altera-lo ?", _
                                            vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                                            "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                               Alterou = True
                            Else
                               .AddNew
                            End If
                        End If
                        
                        !ID_Operador = ComOperador.id
                        !ID_Cliente = ComCliente.id
                        !Data = Date
                        !Dialogo = txtDialogo.Text
                        !Resultado = ComResultado.Text
                        !ID_Motivo = ComMotivo.id
                        !DataCadastro = Date
                        .Update
                        txtAutomatico.Text = !ID_Telemarketing
                        CarregaDados ComCliente.id
                        MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                        SToNew
                        ComOperador.SetFocus
                   End With
GoSToSave:
          S_EndOFMessage
End Sub

Private Sub ActDataAviso_GotFocus()
        ActDataAviso.SelLength = Len(ActDataAviso.Text)
        ActDataAviso.BackColor = IniColorGoFocus
End Sub

Private Sub ActDataAviso_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then TxtDescricaoAviso.SetFocus
End Sub

Private Sub ActDataAviso_LostFocus()
        ActDataAviso.BackColor = IniColorLostFocus
End Sub

Private Sub CmdAgendar_Click()
        StoSaveAgendamento
End Sub

Private Sub CmdAgendar_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then StoSaveAgendamento
End Sub

Private Sub CmdVoltar_Click()
        Me.Width = 7650
        S_CentralizaWin HBSLoc, Me, 800
        ComOperador.SetFocus
End Sub

Private Sub CmdVoltar_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              Me.Width = 7650
              S_CentralizaWin HBSLoc, Me, 800
              ComOperador.SetFocus
            
        End If
End Sub


Private Sub ComCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                If ComCliente.id = 0 Then ComCliente.SetFocus: Exit Sub
                
                Dim rstDadosDoCliente As New ADODB.Recordset
                Dim cmdDadosDoCliente As New ADODB.Command
                
                Set cmdDadosDoCliente.ActiveConnection = CnnConexao
                    cmdDadosDoCliente.CommandText = "SP_ReturnTelemarketingContato"
                Set rstDadosDoCliente = cmdDadosDoCliente.Execute(, ComCliente.id, adCmdStoredProc)
                With rstDadosDoCliente
                     If .RecordCount > 0 Then
                        .MoveLast: .MoveFirst
                        If Not IsNull(!Contato) Then TxtContato.Text = !Contato
                        If Not IsNull(!Telefone) Then txtTelefones.Text = IIf(!Telefone = vbNullString, Null, !Telefone)
                     End If
                     .Close
                     Set rstDadosDoCliente = Nothing
                     Set cmdDadosDoCliente = Nothing
                End With
                CarregaDados ComCliente.id
                txtDialogo.Text = vbNullString
                ComResultado.Text = vbNullString

                ComMotivo.id = 0
                txtDialogo.SetFocus
        End If
End Sub

Private Sub ComMotivo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave
End Sub


Private Sub ComOperador_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If ComOperador.id = 0 Or ComOperador.Text = vbNullString Then
                S_ErroBox "Não foi informado o Vendedor(a) cadastrado(a)", _
                          "Informar o Vendedor(a)", _
                          "Validações de Campos"
                          ComOperador.SetFocus
           Else
                Dim SqlViewCombos As String
                Dim rstCombos As New ADODB.Recordset
                S_Message "Carregando clientes..."
                'Let SqlViewCombos = "Select Cadastro_Clientes.ID_Cliente, Cadastro_Clientes.Nome " & _
                '                    "FROM Cadastro_Clientes Where ((Cadastro_Clientes.FlagExclusao)=False) " & _
                '                    "And Cadastro_Clientes.ID_Representante = " & ComOperador.ID & _
                '                    " Order By Cadastro_Clientes.Nome"
                'rstCombos.Open SqlViewCombos, CnnConexao, adOpenKeyset, adCmdTable
                'rstCombos.Open SqlViewCombos, CnnConexao, adOpenKeyset, adCmdTable
                'With rstCombos
                '     If .RecordCount > 0 Then
               '         .MoveLast
               '         .MoveFirst
               '         ComCliente.DataArray = .GetRows(.RecordCount)
               '      Else
               '         ComCliente.DataArray = Empty
               '      End If
               '      .Close
               '      Set rstCombos = Nothing
               ' End With
                ComCliente.SetFocus
           End If
       End If
       S_EndOFMessage
End Sub


Private Sub ComResultado_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComMotivo.SetFocus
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
        Me.Width = 7755
        Me.Height = 8660
        Me.Top = 60
        S_BackColor Me
                                                 
        Let SqlViewTelemarketing = "Select * From  Movimento_Telemarketing " & _
                                   "Where Movimento_Telemarketing.FlagExclusao =False"
        rstTelemarketing.Open SqlViewTelemarketing, CnnConexao, adOpenKeyset, adCmdTable
                                                 
        SToNew
        SHeaderTelemarketing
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


Private Sub ListViewTelemarketing_DblClick()
        Dim Criterio As String
        Dim rstTelemarketingLancamento As New ADODB.Recordset
        Dim cmdTelemarketingLancamento As New ADODB.Command
        
        Set cmdTelemarketingLancamento.ActiveConnection = CnnConexao
            cmdTelemarketingLancamento.CommandText = "SP_ReturnTelemarketingLancamento"
        Set rstTelemarketingLancamento = cmdTelemarketingLancamento.Execute(, , adCmdStoredProc)
        With rstTelemarketingLancamento
                Let Criterio = "ID_Telemarketing=" & Trim(Mid$((ListViewTelemarketing.SelectedItem.Key), 4, Len(ListViewTelemarketing.SelectedItem.Key) - 3))
                
                If .RecordCount > 0 Then .MoveFirst
                .Find Criterio
                If Not .EOF Then
                        ComOperador.id = !ID_Operador
                        ComCliente.id = !ID_Cliente
                        txtDialogo.Text = IIf(!Dialogo = vbNullString, Null, !Dialogo)
                        ComResultado.Text = IIf(!Resultado = vbNullString, Null, !Resultado)
                        ComMotivo.id = !ID_Motivo
                End If
                .Close
                Set rstTelemarketingLancamento = Nothing
                Set cmdTelemarketingLancamento = Nothing
        End With
End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
               Case 1
                    Me.Width = 7650
                    S_CentralizaWin HBSLoc, Me, 800
                    ComOperador.SetFocus
               Case 2
                    StoSaveAgendamento
        End Select
      
End Sub

Private Sub tooButtom_ButtonClick(ByVal Button As MSComctlLib.Button)
          Select Case Button.Key
                   Case "keyExit": SToExit
                   Case "keyGravar": SToSave
                   Case "keyNovo": SToNew
                   Case "keyAgendar"
                        Me.Width = 13935
                        S_CentralizaWin HBSLoc, Me, 800
                        ActDataAviso.SetFocus
          End Select
End Sub


Private Sub SCombos()

        Dim SqlViewCombos As String
        Dim rstCombos As New ADODB.Recordset
        
        S_Message "Carregando clientes..."
        rstCombos.Open "Pesquisa_Telemarketing", CnnConexao, adOpenKeyset, adCmdTable
        With rstCombos
             If .RecordCount > 0 Then
                .MoveLast
                .MoveFirst
                ComCliente.DataArray = .GetRows(.RecordCount)
             Else
                ComCliente.DataArray = Empty
             End If
             .Close
             Set rstCombos = Nothing
        End With
        
     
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
             Set rstCombos = Nothing
        End With
        
        rstCombos.Open "Pesquisa_Motivo", CnnConexao, adOpenKeyset, adCmdTable
        With rstCombos
             If .RecordCount > 0 Then
                .MoveLast
                .MoveFirst
                ComMotivo.DataArray = .GetRows(.RecordCount)
             Else
                ComMotivo.DataArray = Empty
             End If
             .Close
             Set rstCombos = Nothing
        End With
        
        S_Message "Carregando resultados..."
        ComResultado.Clear
        ComResultado.AddItem "Produtivo"
        ComResultado.AddItem "Improdutivo"
        
End Sub

Private Sub TxtDescricaoAviso_GotFocus()
        TxtDescricaoAviso.SelLength = TxtDescricaoAviso.MaxLength
        TxtDescricaoAviso.BackColor = IniColorGoFocus
End Sub

Private Sub TxtDescricaoAviso_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
End Sub

Private Sub TxtDescricaoAviso_LostFocus()
        TxtDescricaoAviso.BackColor = IniColorLostFocus
End Sub

Private Sub txtDialogo_GotFocus()
        txtDialogo.SelLength = txtDialogo.MaxLength
        txtDialogo.BackColor = IniColorGoFocus
End Sub

Private Sub txtDialogo_KeyPress(KeyAscii As Integer)
        'If KeyAscii = vbKeyReturn Then ComResultado.SetFocus
End Sub

Private Function FTelemarketing(aField As String, aAba As Integer) As Boolean
        Dim Flag As Boolean
        
        Let Flag = True
        Select Case aField
               Case "Operador"
                    If ComOperador.id = 0 Then
                        S_ErroBox "Não foi informado nenhum Operador de Telemarketing...", _
                                  "Informe um Operador...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
               Case "Cliente"
                    If ComCliente.id = 0 Then
                        S_ErroBox "Não foi informado nenhum Cliente...", _
                                  "Informe um cliente...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
               Case "Dialogo"
                    If Trim(txtDialogo.Text) = vbNullString Then
                          S_ErroBox "Não foi informado o dialogo com o cliente", _
                                    "Informar Dialogo.", _
                                    "Validações de Campos"
                          Flag = False
                    End If
               Case "Resultado"
                    If Trim(ComResultado.Text) = vbNullString Then
                          S_ErroBox "Não foi informado o resultado do dialogo", _
                                    "Informar Resultado.", _
                                    "Validações de Campos"
                          Flag = False
                    End If
               Case "Motivo"
                    If Trim(ComMotivo.id) = 0 Then
                          S_ErroBox "Não foi informado o motivo do resultado do dialogo", _
                                    "Informar motivo.", _
                                    "Validações de Campos"
                          Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case aField
                  Case "Cliente": ComCliente.SetFocus
                  Case "Dialogo": txtDialogo.SetFocus
                  Case "Resultado": ComResultado.SetFocus
                  Case "Motivo": ComMotivo.SetFocus
           End Select
        End If
        FTelemarketing = Flag
End Function


Private Function CarregaDados(ArgID As Integer)
        
        Dim rstTelemarketingCliente As New ADODB.Recordset
        Dim cmdTelemarketingCliente As New ADODB.Command
        
        Set cmdTelemarketingCliente.ActiveConnection = CnnConexao
            cmdTelemarketingCliente.CommandText = "SP_ReturnTelemarketing"
        Set rstTelemarketingCliente = cmdTelemarketingCliente.Execute(, ArgID, adCmdStoredProc)
        ListViewTelemarketing.ListItems.Clear
        With rstTelemarketingCliente
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
        
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                                 Set LiTelemarketingID = ListViewTelemarketing.ListItems.Add(, "ID" & Str(!ID_Telemarketing), !ID_Telemarketing)
                                 LiTelemarketingID.SubItems(1) = IIf(IsNull(!Data), vbNullString, !Data)
                                 LiTelemarketingID.SubItems(2) = IIf(IsNull(!Dialogo), vbNullString, !Dialogo)
                                 LiTelemarketingID.SubItems(3) = IIf(IsNull(!Resultado), vbNullString, !Resultado)
                                 LiTelemarketingID.SubItems(4) = !ID_Telemarketing
                                 .MoveNext
                    Loop
                End If
                .Close
                Set rstTelemarketingCliente = Nothing
                Set cmdTelemarketingCliente = Nothing
             End If
        End With

End Function


Private Sub SHeaderTelemarketing()

       With ListViewTelemarketing
             .ColumnHeaders.Clear
             .ListItems.Clear
             .ColumnHeaders.Add , , "ID", 0
             .ColumnHeaders.Add , , "Data", 1100, lvwColumnLeft
             .ColumnHeaders.Add , , "Dialogo", 5000, lvwColumnLeft
             .ColumnHeaders.Add , , "Resultado", 1000, lvwColumnLeft
             .ColumnHeaders.Add , , "ID", 0
        End With
End Sub
